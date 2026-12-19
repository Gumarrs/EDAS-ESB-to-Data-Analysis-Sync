/**
 * KONFIGURASI UTAMA (Sesuai 3 Folder Utama - LOGIC TIDAK DIUBAH)
 */
const CONFIG = {
  ROOT_ESB_FOLDER_ID: '16KauA46WilxqK7ySNSHCx2watpsR6qfp',
  ROOT_RUMUS_FOLDER_ID: '1icX7aOVsj_8Ea78MdpoC5dY99dlFqp3a',
  ROOT_DA_FOLDER_ID: '1aCrBGhehx3Zhgm-vRwS524-fcjZyT3hw',
  SHEETS: {
    REPORT: 'REPORT',
    UPDATE: 'UPDATE',
    TARGET_DA: 'Sold - Item'
  },
  // Optimasi kecepatan (tanpa mengubah logika kalkulasi)
  CACHE_TTL_INIT_SEC: 300,      // Cache config awal 5 menit
  CACHE_TTL_FOLDER_SEC: 600,    // Cache ID folder store 10 menit
  CALC_WAIT_MS: 150,            // Wait awal setelah flush (auto-retry jika rumus belum siap)
  CALC_RETRY_WAIT_MS: 250,      // Wait retry bila kolom SOLD masih kosong sesaat
  MAX_CALC_RETRIES: 1,
  LOCK_WAIT_MS: 60000
};

const BULAN_ID = [
  'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
  'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'
];

/**
 * Kamus variasi nama bulan (Indonesia, Inggris, singkatan, dan typo umum)
 */
const MONTH_ALIASES = [
  ['januari', 'january', 'jan'],
  ['februari', 'february', 'feb', 'pebruari'],
  ['maret', 'march', 'mar'],
  ['april', 'apr'],
  ['mei', 'may'],
  ['juni', 'june', 'jun'],
  ['juli', 'july', 'jul'],
  ['agustus', 'august', 'agu', 'ags', 'aug', 'agust'],
  ['september', 'sept', 'sep'],
  ['oktober', 'october', 'okt', 'oct'],
  ['november', 'nov', 'nopember', 'nop'],
  ['desember', 'december', 'des', 'dec']
];

const CACHE_KEYS = {
  INIT_CONFIG: 'ESB_INIT_CONFIG_V3',
  STORE_IDS: 'ESB_STORE_IDS_V3'
};

const HAS_SHEETS_API = (function () {
  return typeof Sheets !== 'undefined' && Sheets.Spreadsheets && Sheets.Spreadsheets.Values;
})();

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('ESB Auto-Processor & Sync')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function cleanName_(str) {
  return String(str || '')
    .replace(/^\d+\s*[.\-_)]\s*/, '')
    .replace(/\b20\d{2}\s*[-–—]\s*/, '')
    .toLowerCase()
    .trim();
}

function matchesMonth_(text, monthIndex) {
  const lower = String(text || '').toLowerCase();
  const aliases = MONTH_ALIASES[monthIndex] || [];
  return aliases.some(alias => {
    const regex = new RegExp(`(^|[^a-z])${alias}([^a-z]|$)`, 'i');
    return regex.test(lower);
  });
}

/**
 * Mengambil data awal untuk UI (Cache 5 menit + index ID folder store 10 menit)
 */
function getInitialConfig(forceRefresh) {
  const cache = CacheService.getScriptCache();
  if (!forceRefresh) {
    const cached = cache.get(CACHE_KEYS.INIT_CONFIG);
    if (cached) {
      return JSON.parse(cached);
    }
  }

  const esbRoot = DriveApp.getFolderById(CONFIG.ROOT_ESB_FOLDER_ID);
  const storeFolders = esbRoot.getFolders();
  const stores = [];
  const storeFolderIds = {};

  while (storeFolders.hasNext()) {
    const f = storeFolders.next();
    const name = f.getName();
    stores.push(name);
    storeFolderIds[name] = f.getId();
  }
  stores.sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));

  const rumusRoot = DriveApp.getFolderById(CONFIG.ROOT_RUMUS_FOLDER_ID);
  const offlineMasters = listSheetsInSubfolder_(rumusRoot, 'offline');
  const onlineMasters = listSheetsInSubfolder_(rumusRoot, 'online');

  const payload = {
    stores,
    offlineMasters,
    onlineMasters,
    storeFolderIds,
    sheetsApiEnabled: HAS_SHEETS_API
  };

  try {
    cache.put(CACHE_KEYS.INIT_CONFIG, JSON.stringify(payload), CONFIG.CACHE_TTL_INIT_SEC);
    cache.put(CACHE_KEYS.STORE_IDS, JSON.stringify(storeFolderIds), CONFIG.CACHE_TTL_FOLDER_SEC);
  } catch (e) {}

  return payload;
}

function listSheetsInSubfolder_(parentFolder, subName) {
  const folder = findSubfolderCaseInsensitive_(parentFolder, subName);
  if (!folder) return [];
  const files = folder.getFiles();
  const result = [];
  while (files.hasNext()) {
    const file = files.next();
    if (file.getMimeType() === MimeType.GOOGLE_SHEETS) {
      result.push({ id: file.getId(), name: file.getName() });
    }
  }
  return result.sort((a, b) => a.name.localeCompare(b.name));
}

/**
 * Pre-check sebelum proses: Single-pass scan folder Data Analysis per Store & Bulan.
 */
function checkDataAnalysisFiles(storeNames, year, monthIndex) {
  const daRoot = DriveApp.getFolderById(CONFIG.ROOT_DA_FOLDER_ID);
  const bulanName = BULAN_ID[monthIndex];
  const yearStr = String(year);

  let monthFolder = null;
  let monthOnlyCandidate = null;
  const subFolders = daRoot.getFolders();
  const availableFolders = [];

  // SINGLE PASS: cari tahun+bulan sekaligus simpan kandidat bulan saja (tanpa scan ulang)
  while (subFolders.hasNext()) {
    const f = subFolders.next();
    const fname = f.getName();
    availableFolders.push(fname);
    if (matchesMonth_(fname, monthIndex)) {
      if (fname.includes(yearStr)) {
        monthFolder = f;
        break;
      }
      if (!monthOnlyCandidate) {
        monthOnlyCandidate = f;
      }
    }
  }

  if (!monthFolder && monthOnlyCandidate) {
    monthFolder = monthOnlyCandidate;
  }

  if (!monthFolder) {
    return {
      ok: false,
      message: `Folder bulan "${year} - ${bulanName}" tidak ditemukan di Data Analysis.\nFolder yang tersedia: ${availableFolders.join(', ') || '(kosong)'}`
    };
  }

  const allFiles = [];
  const files = monthFolder.getFiles();
  while (files.hasNext()) {
    const f = files.next();
    if (f.getMimeType() === MimeType.GOOGLE_SHEETS) {
      const name = f.getName();
      allFiles.push({
        id: f.getId(),
        name,
        lower: name.toLowerCase(),
        clean: cleanName_(name)
      });
    }
  }

  const mapping = {};
  storeNames.forEach(store => {
    const cleanStore = cleanName_(store);
    const matches = allFiles
      .filter(f => f.lower.includes(cleanStore) || f.clean.includes(cleanStore))
      .map(f => ({ id: f.id, name: f.name }));
    mapping[store] = matches;
  });

  return { ok: true, folderName: monthFolder.getName(), mapping };
}

/**
 * FUNGSI CEPAT (TURBO BATCH):
 * - Drive scan, konversi file Excel, dan penulisan file DA berjalan DI LUAR lock.
 * - LockService hanya mengunci bagian kritis Master (REPORT → flush → UPDATE).
 * - Aman dipanggil paralel 2–3 store sekaligus dari UI!
 * - Business logic 100% IDENTIK dengan versi sebelumnya.
 */
function processStoreBatch(payload) {
  const { storeName, daFileId, dates, tipes, offMasterId, onMasterId, storeFolderId } = payload;
  const batchStart = Date.now();
  const logs = [];
  let okCount = 0;
  let failCount = 0;
  let readMsTotal = 0;
  let calcMsTotal = 0;
  let writeMsTotal = 0;
  let itemsTotal = 0;

  const tempFileIds = [];

  try {
    // ------------------------------------------------------------------
    // FASE 1 (LOCK-FREE): Validasi DA + Scan ESB + Baca seluruh file mentah
    // ------------------------------------------------------------------
    const readStart = Date.now();
    const storeFolder = resolveStoreFolder_(storeName, storeFolderId);
    const monthFolderCache = {}; // Cache folder bulan (dipakai ulang OFFLINE & ONLINE)
    const fileIndexCache = {};   // Cache Map<day, fileMeta> per (year_month_tipe)

    // Siapkan tugas yang file mentahnya ditemukan & valid
    const preparedTasks = [];

    for (const dateStr of dates) {
      const [yearStr, monthStr, dayStr] = dateStr.split('-');
      const monthIndex = parseInt(monthStr, 10) - 1;
      const day = parseInt(dayStr, 10);
      const bulanName = BULAN_ID[monthIndex];

      for (const tipe of tipes) {
        if ((tipe === 'OFFLINE' && !offMasterId) || (tipe === 'ONLINE' && !onMasterId)) {
          failCount++;
          logs.push({
            success: false,
            status: 'FAIL',
            dateStr,
            day,
            tipe,
            storeName,
            message: `[FAIL] Tab REPORT/UPDATE tidak lengkap di master ${tipe}`
          });
          continue;
        }

        const cacheKey = `${yearStr}_${monthIndex}_${tipe}`;
        if (!fileIndexCache[cacheKey]) {
          fileIndexCache[cacheKey] = buildEsbFileIndexForMonth_(
            storeFolder,
            yearStr,
            monthIndex,
            tipe,
            monthFolderCache
          );
        }

        const rawFileMeta = findFileByDayFast_(fileIndexCache[cacheKey], day);
        if (!rawFileMeta) {
          failCount++;
          logs.push({
            success: false,
            status: 'SKIP',
            dateStr,
            day,
            tipe,
            storeName,
            message: `[SKIP] ${storeName} | ${day} ${bulanName} | ${tipe} — file mentah tidak ditemukan`
          });
          continue;
        }

        const rawValues = readSpreadsheetValuesFast_(rawFileMeta, tempFileIds);
        if (!rawValues || rawValues.length === 0) {
          failCount++;
          logs.push({
            success: false,
            status: 'FAIL',
            dateStr,
            day,
            tipe,
            storeName,
            message: `[FAIL] ${storeName} | ${day} ${bulanName} | ${tipe} — file kosong`
          });
          continue;
        }

        let dataToPaste = [];
        if (tipe === 'OFFLINE') {
          if (rawValues.length <= 12) {
            failCount++;
            logs.push({
              success: false,
              status: 'FAIL',
              dateStr,
              day,
              tipe,
              storeName,
              message: `[FAIL] ${storeName} | ${day} ${bulanName} | OFFLINE — baris < 13`
            });
            continue;
          }
          dataToPaste = rawValues.slice(12);
        } else {
          // ONLINE: potong/pad tepat 46 kolom (A - AT), kolom AU - AX tidak disentuh
          dataToPaste = rawValues.map(row => {
            const sliced = row.length >= 46 ? row.slice(0, 46) : row.slice();
            while (sliced.length < 46) sliced.push('');
            return sliced;
          });
        }

        preparedTasks.push({
          dateStr,
          day,
          bulanName,
          tipe,
          dataToPaste,
          targetCol: tipe === 'OFFLINE' ? 5 + (day - 1) * 3 : 6 + (day - 1) * 3
        });
      }
    }
    readMsTotal = Date.now() - readStart;

    if (preparedTasks.length === 0) {
      return {
        logs,
        okCount,
        failCount,
        storeName,
        totalMs: Date.now() - batchStart,
        readMs: readMsTotal,
        calcMs: 0,
        writeMs: 0,
        itemsTotal: 0,
        engine: HAS_SHEETS_API ? 'SheetsAPI+Lock' : 'SpreadsheetApp+Lock'
      };
    }

    // ------------------------------------------------------------------
    // FASE 2 (SCOPED MASTER LOCK): Tempel REPORT → flush → baca UPDATE col C
    // Hanya bagian ini yang memegang lock sehingga store lain bisa kerja paralel!
    // ------------------------------------------------------------------
    const calcStart = Date.now();
    const lock = LockService.getScriptLock();
    const masterCache = {};
    const pendingDaWrites = [];

    for (const task of preparedTasks) {
      const { dateStr, day, bulanName, tipe, dataToPaste, targetCol } = task;
      const itemStart = Date.now();
      let acquired = false;

      try {
        lock.waitLock(CONFIG.LOCK_WAIT_MS);
        acquired = true;

        // Buka handle master sekali per batch & tipe
        if (!masterCache[tipe]) {
          const masterId = tipe === 'OFFLINE' ? offMasterId : onMasterId;
          const ss = SpreadsheetApp.openById(masterId);
          masterCache[tipe] = {
            id: masterId,
            report: ss.getSheetByName(CONFIG.SHEETS.REPORT),
            update: ss.getSheetByName(CONFIG.SHEETS.UPDATE)
          };
        }

        const master = masterCache[tipe];
        if (!master || !master.report || !master.update) {
          failCount++;
          logs.push({
            success: false,
            status: 'FAIL',
            dateStr,
            day,
            tipe,
            storeName,
            message: `[FAIL] Tab REPORT/UPDATE tidak lengkap di master ${tipe}`
          });
          continue;
        }

        const reportSheet = master.report;
        const pasteRows = dataToPaste.length;
        const pasteCols = dataToPaste[0].length;
        const lastRowReport = reportSheet.getLastRow();

        // Tempel data baru dulu (langsung menimpa rectangle lama)
        reportSheet.getRange(1, 1, pasteRows, pasteCols).setValues(dataToPaste);

        // Differential tail clear: hanya hapus sisa baris/kolom di luar data baru
        if (tipe === 'ONLINE') {
          // ONLINE: HANYA bersihkan sisa baris pada kolom A - AT (46 kolom), JANGAN sentuh AU - AX!
          if (lastRowReport > pasteRows) {
            reportSheet.getRange(pasteRows + 1, 1, lastRowReport - pasteRows, 46).clearContent();
          }
        } else {
          // OFFLINE: bersihkan sisa kolom/baris di luar data baru (minimal sampai kolom 46)
          const lastColReport = Math.max(reportSheet.getLastColumn(), 46);
          if (lastColReport > pasteCols) {
            reportSheet.getRange(1, pasteCols + 1, pasteRows, lastColReport - pasteCols).clearContent();
          }
          if (lastRowReport > pasteRows) {
            reportSheet.getRange(pasteRows + 1, 1, lastRowReport - pasteRows, lastColReport).clearContent();
          }
        }

        SpreadsheetApp.flush();
        Utilities.sleep(CONFIG.CALC_WAIT_MS);

        // Baca hasil kolom C (SOLD) mulai baris 2 (0 tetap dihitung)
        const updateSheet = master.update;
        let soldValues = readSoldColumnWithRetry_(updateSheet, master.id);

        if (soldValues === null) {
          failCount++;
          logs.push({
            success: false,
            status: 'FAIL',
            dateStr,
            day,
            tipe,
            storeName,
            durationMs: Date.now() - itemStart,
            message: `[FAIL] ${storeName} | ${day} ${bulanName} | ${tipe} — tab UPDATE kosong`
          });
          continue;
        }

        if (soldValues.length === 0) {
          failCount++;
          logs.push({
            success: false,
            status: 'FAIL',
            dateStr,
            day,
            tipe,
            storeName,
            durationMs: Date.now() - itemStart,
            message: `[FAIL] ${storeName} | ${day} ${bulanName} | ${tipe} — kolom SOLD kosong semua`
          });
          continue;
        }

        pendingDaWrites.push({
          dateStr,
          day,
          bulanName,
          tipe,
          targetCol,
          colLetter: columnToLetter_(targetCol),
          soldValues,
          itemMs: Date.now() - itemStart
        });
      } finally {
        if (acquired) {
          lock.releaseLock();
        }
      }
    }
    calcMsTotal = Date.now() - calcStart;

    // ------------------------------------------------------------------
    // FASE 3 (LOCK-FREE): Tulis semua hasil kolom ke Data Analysis
    // ------------------------------------------------------------------
    const writeStart = Date.now();
    if (pendingDaWrites.length > 0) {
      let writtenViaApi = false;

      if (HAS_SHEETS_API) {
        try {
          const dataBatch = pendingDaWrites.map(w => ({
            range: `'${CONFIG.SHEETS.TARGET_DA}'!${w.colLetter}5:${w.colLetter}${4 + w.soldValues.length}`,
            values: w.soldValues
          }));
          Sheets.Spreadsheets.Values.batchUpdate(
            { valueInputOption: 'RAW', data: dataBatch },
            daFileId
          );
          writtenViaApi = true;
        } catch (apiErr) {
          writtenViaApi = false;
        }
      }

      if (!writtenViaApi) {
        const daSs = SpreadsheetApp.openById(daFileId);
        const daSheet = daSs.getSheetByName(CONFIG.SHEETS.TARGET_DA);
        if (!daSheet) {
          return {
            logs: logs.concat([{
              success: false,
              status: 'FAIL',
              storeName,
              message: `[FAIL] Tab '${CONFIG.SHEETS.TARGET_DA}' tidak ditemukan di file DA ${storeName}`
            }]),
            okCount,
            failCount: failCount + pendingDaWrites.length,
            storeName,
            totalMs: Date.now() - batchStart,
            readMs: readMsTotal,
            calcMs: calcMsTotal,
            writeMs: Date.now() - writeStart,
            itemsTotal
          };
        }

        for (const w of pendingDaWrites) {
          daSheet.getRange(5, w.targetCol, w.soldValues.length, 1).setValues(w.soldValues);
        }
      }

      for (const w of pendingDaWrites) {
        okCount++;
        itemsTotal += w.soldValues.length;
        logs.push({
          success: true,
          status: 'OK',
          dateStr: w.dateStr,
          day: w.day,
          tipe: w.tipe,
          storeName,
          itemsCount: w.soldValues.length,
          colLetter: w.colLetter,
          durationMs: w.itemMs,
          message: `[OK] ${storeName} | ${w.day} ${w.bulanName} | ${w.tipe} → ${w.soldValues.length} item (Kolom ${w.colLetter})`
        });
      }
    }
    writeMsTotal = Date.now() - writeStart;

    return {
      logs,
      okCount,
      failCount,
      storeName,
      totalMs: Date.now() - batchStart,
      readMs: readMsTotal,
      calcMs: calcMsTotal,
      writeMs: writeMsTotal,
      itemsTotal,
      engine: HAS_SHEETS_API ? 'SheetsAPI+Lock' : 'SpreadsheetApp+Lock'
    };
  } catch (err) {
    logs.push({
      success: false,
      status: 'ERROR',
      storeName,
      message: `[ERROR] ${storeName}: ${err.message}`
    });
    return {
      logs,
      okCount,
      failCount: failCount + 1,
      storeName,
      totalMs: Date.now() - batchStart,
      readMs: readMsTotal,
      calcMs: calcMsTotal,
      writeMs: writeMsTotal,
      itemsTotal
    };
  } finally {
    // Hapus semua file konversi sementara di akhir batch (non-blocking pada loop utama)
    removeTempFiles_(tempFileIds);
  }
}

/**
 * Baca kolom C (SOLD) dengan 1x auto-retry jika rumus masih menghitung
 */
function readSoldColumnWithRetry_(updateSheet, masterId) {
  for (let attempt = 0; attempt <= CONFIG.MAX_CALC_RETRIES; attempt++) {
    const lastRowUpdate = updateSheet.getLastRow();
    if (lastRowUpdate < 2) {
      if (attempt < CONFIG.MAX_CALC_RETRIES) {
        SpreadsheetApp.flush();
        Utilities.sleep(CONFIG.CALC_RETRY_WAIT_MS);
        continue;
      }
      return null;
    }

    let soldColRaw;
    if (HAS_SHEETS_API) {
      try {
        const res = Sheets.Spreadsheets.Values.get(
          masterId,
          `'${CONFIG.SHEETS.UPDATE}'!C2:C${lastRowUpdate}`,
          { valueRenderOption: 'UNFORMATTED_VALUE' }
        );
        soldColRaw = res.values || [];
      } catch (e) {
        soldColRaw = updateSheet.getRange(2, 3, lastRowUpdate - 1, 1).getValues();
      }
    } else {
      soldColRaw = updateSheet.getRange(2, 3, lastRowUpdate - 1, 1).getValues();
    }

    let endIdx = -1;
    for (let i = soldColRaw.length - 1; i >= 0; i--) {
      const val = soldColRaw[i] ? soldColRaw[i][0] : '';
      if (val !== '' && val !== null && val !== undefined) {
        endIdx = i;
        break;
      }
    }

    if (endIdx !== -1) {
      // Pastikan tiap baris berupa array 1 elemen [val]
      const out = new Array(endIdx + 1);
      for (let i = 0; i <= endIdx; i++) {
        out[i] = [soldColRaw[i] && soldColRaw[i][0] !== undefined ? soldColRaw[i][0] : ''];
      }
      return out;
    }

    if (attempt < CONFIG.MAX_CALC_RETRIES) {
      SpreadsheetApp.flush();
      Utilities.sleep(CONFIG.CALC_RETRY_WAIT_MS);
    }
  }
  return [];
}

/**
 * Resolusi folder store langsung via ID cache (O(1)), fallback scan bila cache kosong
 */
function resolveStoreFolder_(storeName, providedFolderId) {
  if (providedFolderId) {
    try {
      return DriveApp.getFolderById(providedFolderId);
    } catch (e) {}
  }

  try {
    const rawMap = CacheService.getScriptCache().get(CACHE_KEYS.STORE_IDS);
    if (rawMap) {
      const map = JSON.parse(rawMap);
      if (map[storeName]) {
        return DriveApp.getFolderById(map[storeName]);
      }
    }
  } catch (e) {}

  const esbRoot = DriveApp.getFolderById(CONFIG.ROOT_ESB_FOLDER_ID);
  const cleanTargetStore = cleanName_(storeName);
  const sFolders = esbRoot.getFolders();
  while (sFolders.hasNext()) {
    const f = sFolders.next();
    const fname = f.getName();
    if (fname.toLowerCase().trim() === storeName.toLowerCase().trim() || cleanName_(fname) === cleanTargetStore) {
      return f;
    }
  }
  return null;
}

/**
 * Indeks semua file bulan ESB 1x lalu simpan baseName (hindari file.getName() berulang)
 */
function buildEsbFileIndexForMonth_(storeFolder, yearStr, monthIndex, tipe, monthFolderCache) {
  if (!storeFolder) return [];
  const monthKey = `${yearStr}_${monthIndex}`;

  if (!(monthKey in monthFolderCache)) {
    let yearFolder = findSubfolderCaseInsensitive_(storeFolder, yearStr);
    if (!yearFolder) {
      const yFolders = storeFolder.getFolders();
      while (yFolders.hasNext()) {
        const f = yFolders.next();
        if (f.getName().includes(yearStr)) {
          yearFolder = f;
          break;
        }
      }
    }
    if (!yearFolder) {
      monthFolderCache[monthKey] = null;
    } else {
      let monthFolder = null;
      const mFolders = yearFolder.getFolders();
      while (mFolders.hasNext()) {
        const f = mFolders.next();
        if (matchesMonth_(f.getName(), monthIndex)) {
          monthFolder = f;
          break;
        }
      }
      monthFolderCache[monthKey] = monthFolder;
    }
  }

  const monthFolder = monthFolderCache[monthKey];
  if (!monthFolder) return [];

  let targetFolder = monthFolder;
  if (tipe === 'ONLINE') {
    let onlineFolder = null;
    const subFolders = monthFolder.getFolders();
    while (subFolders.hasNext()) {
      const f = subFolders.next();
      if (f.getName().toLowerCase().includes('online')) {
        onlineFolder = f;
        break;
      }
    }
    if (!onlineFolder) return [];
    targetFolder = onlineFolder;
  }

  const index = [];
  const files = targetFolder.getFiles();
  while (files.hasNext()) {
    const file = files.next();
    const name = file.getName();
    index.push({
      id: file.getId(),
      name,
      baseName: name.replace(/\.(xlsx|xls|csv)$/i, '').trim(),
      mimeType: file.getMimeType(),
      fileRef: file
    });
  }
  return index;
}

function findFileByDayFast_(fileIndex, day) {
  if (!fileIndex || fileIndex.length === 0) return null;
  const dayRegex = new RegExp(`[-_\\s]0?${day}(\\D|$)`);
  for (let i = 0; i < fileIndex.length; i++) {
    const item = fileIndex[i];
    if (dayRegex.test(item.baseName) || item.baseName.endsWith(` ${day}`) || item.baseName.endsWith(`-${day}`)) {
      return item;
    }
  }
  return null;
}

function findSubfolderCaseInsensitive_(parent, name) {
  const target = String(name || '').toLowerCase().trim();
  const folders = parent.getFolders();
  while (folders.hasNext()) {
    const f = folders.next();
    if (f.getName().toLowerCase().trim() === target) {
      return f;
    }
  }
  return null;
}

/**
 * Baca spreadsheet cepat (Sheets API bila aktif, fallback SpreadsheetApp).
 * File Excel/CSV dikonversi kompatibel Drive API v2 & v3, cleanup di akhir batch.
 */
function readSpreadsheetValuesFast_(fileMeta, tempFileIds) {
  if (fileMeta.mimeType === MimeType.GOOGLE_SHEETS) {
    return readFirstSheetValues_(fileMeta.id);
  }

  const blob = fileMeta.fileRef.getBlob();
  const tempId = convertBlobToTempSheet_(blob, 'TEMP_ESB_' + fileMeta.name);
  tempFileIds.push(tempId);
  return readFirstSheetValues_(tempId);
}

function readFirstSheetValues_(spreadsheetId) {
  if (HAS_SHEETS_API) {
    try {
      const meta = Sheets.Spreadsheets.get(spreadsheetId, {
        fields: 'sheets.properties.title'
      });
      const firstTitle = meta.sheets[0].properties.title;
      const res = Sheets.Spreadsheets.Values.get(
        spreadsheetId,
        `'${firstTitle.replace(/'/g, "''")}'`,
        { valueRenderOption: 'UNFORMATTED_VALUE' }
      );
      return res.values || [];
    } catch (e) {}
  }
  return SpreadsheetApp.openById(spreadsheetId).getSheets()[0].getDataRange().getValues();
}

function convertBlobToTempSheet_(blob, title) {
  // Drive API v2 (Drive.Files.insert)
  if (typeof Drive.Files.insert === 'function') {
    const tempFile = Drive.Files.insert(
      { title, mimeType: MimeType.GOOGLE_SHEETS },
      blob
    );
    return tempFile.id;
  }
  // Drive API v3 (Drive.Files.create)
  const tempFile = Drive.Files.create(
    { name: title, mimeType: MimeType.GOOGLE_SHEETS },
    blob
  );
  return tempFile.id;
}

function removeTempFiles_(ids) {
  for (let i = 0; i < ids.length; i++) {
    try {
      Drive.Files.remove(ids[i]);
    } catch (e) {}
  }
}

function columnToLetter_(column) {
  let temp, letter = '';
  while (column > 0) {
    temp = (column - 1) % 26;
    letter = String.fromCharCode(temp + 65) + letter;
    column = (column - temp - 1) / 26;
  }
  return letter;
}
