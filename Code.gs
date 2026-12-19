/**
 * KONFIGURASI UTAMA (Sesuai 3 Folder Utama)
 */
const CONFIG = {
  ROOT_ESB_FOLDER_ID: '16KauA46WilxqK7ySNSHCx2watpsR6qfp',
  ROOT_RUMUS_FOLDER_ID: '1icX7aOVsj_8Ea78MdpoC5dY99dlFqp3a',
  ROOT_DA_FOLDER_ID: '1aCrBGhehx3Zhgm-vRwS524-fcjZyT3hw',
  SHEETS: {
    REPORT: 'REPORT',
    UPDATE: 'UPDATE',
    TARGET_DA: 'Sold - Item'
  }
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
 * Mengambil data awal untuk UI (Cache 5 menit agar loading Web App instan)
 */
function getInitialConfig(forceRefresh) {
  const cache = CacheService.getScriptCache();
  if (!forceRefresh) {
    const cached = cache.get('ESB_INIT_CONFIG_V2');
    if (cached) {
      return JSON.parse(cached);
    }
  }

  const esbRoot = DriveApp.getFolderById(CONFIG.ROOT_ESB_FOLDER_ID);
  const storeFolders = esbRoot.getFolders();
  const stores = [];
  while (storeFolders.hasNext()) {
    stores.push(storeFolders.next().getName());
  }
  stores.sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));

  const rumusRoot = DriveApp.getFolderById(CONFIG.ROOT_RUMUS_FOLDER_ID);
  const offlineMasters = listSheetsInSubfolder_(rumusRoot, 'offline');
  const onlineMasters = listSheetsInSubfolder_(rumusRoot, 'online');

  const payload = { stores, offlineMasters, onlineMasters };
  try {
    cache.put('ESB_INIT_CONFIG_V2', JSON.stringify(payload), 300);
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
 * Pre-check sebelum proses: mencari file Data Analysis per Store & Bulan.
 */
function checkDataAnalysisFiles(storeNames, year, monthIndex) {
  const daRoot = DriveApp.getFolderById(CONFIG.ROOT_DA_FOLDER_ID);
  const bulanName = BULAN_ID[monthIndex];
  const yearStr = String(year);

  let monthFolder = null;
  const subFolders = daRoot.getFolders();
  const availableFolders = [];

  while (subFolders.hasNext()) {
    const f = subFolders.next();
    const fname = f.getName();
    availableFolders.push(fname);
    if (fname.includes(yearStr) && matchesMonth_(fname, monthIndex)) {
      monthFolder = f;
      break;
    }
  }

  if (!monthFolder) {
    const retryFolders = daRoot.getFolders();
    while (retryFolders.hasNext()) {
      const f = retryFolders.next();
      if (matchesMonth_(f.getName(), monthIndex)) {
        monthFolder = f;
        break;
      }
    }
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
      allFiles.push({ id: f.getId(), name: f.getName() });
    }
  }

  const mapping = {};
  storeNames.forEach(store => {
    const cleanStore = cleanName_(store);
    const matches = allFiles.filter(f => {
      const fnameLower = f.name.toLowerCase();
      return fnameLower.includes(cleanStore) || cleanName_(f.name).includes(cleanStore);
    });
    mapping[store] = matches;
  });

  return { ok: true, folderName: monthFolder.getName(), mapping };
}

/**
 * FUNGSI CEPAT (BATCH): Memproses 1 Store untuk BANYAK TANGGAL + TIPE sekaligus.
 * Menghemat waktu drastis karena folder ESB & file Data Analysis hanya dibuka 1x per store.
 */
function processStoreBatch(payload) {
  const { storeName, daFileId, dates, tipes, offMasterId, onMasterId } = payload;
  const lock = LockService.getScriptLock();
  const logs = [];
  let okCount = 0;
  let failCount = 0;

  try {
    lock.waitLock(60000);

    // 1. Buka file Data Analysis 1x saja untuk seluruh tanggal store ini
    const daSs = SpreadsheetApp.openById(daFileId);
    const daSheet = daSs.getSheetByName(CONFIG.SHEETS.TARGET_DA);
    if (!daSheet) {
      return {
        logs: [{ success: false, message: `[FAIL] Tab '${CONFIG.SHEETS.TARGET_DA}' tidak ditemukan di file DA ${storeName}` }],
        okCount: 0,
        failCount: dates.length * tipes.length
      };
    }

    // 2. Buka Master Spreadsheet hanya yang dibutuhkan (1x saja per batch)
    const masterCache = {};
    if (tipes.includes('OFFLINE') && offMasterId) {
      const ss = SpreadsheetApp.openById(offMasterId);
      masterCache['OFFLINE'] = {
        report: ss.getSheetByName(CONFIG.SHEETS.REPORT),
        update: ss.getSheetByName(CONFIG.SHEETS.UPDATE)
      };
    }
    if (tipes.includes('ONLINE') && onMasterId) {
      const ss = SpreadsheetApp.openById(onMasterId);
      masterCache['ONLINE'] = {
        report: ss.getSheetByName(CONFIG.SHEETS.REPORT),
        update: ss.getSheetByName(CONFIG.SHEETS.UPDATE)
      };
    }

    // 3. Cache daftar file di folder bulan agar tidak scan Drive berulang kali per tanggal
    const folderFilesCache = {};

    for (const dateStr of dates) {
      const [yearStr, monthStr, dayStr] = dateStr.split('-');
      const monthIndex = parseInt(monthStr, 10) - 1;
      const day = parseInt(dayStr, 10);
      const bulanName = BULAN_ID[monthIndex];

      for (const tipe of tipes) {
        const master = masterCache[tipe];
        if (!master || !master.report || !master.update) {
          failCount++;
          logs.push({ success: false, message: `[FAIL] Tab REPORT/UPDATE tidak lengkap di master ${tipe}` });
          continue;
        }

        const cacheKey = `${yearStr}_${monthIndex}_${tipe}`;
        if (!folderFilesCache[cacheKey]) {
          folderFilesCache[cacheKey] = listEsbFilesForMonth_(storeName, yearStr, monthIndex, tipe);
        }

        const rawFile = findFileByDayFromList_(folderFilesCache[cacheKey], day);
        if (!rawFile) {
          failCount++;
          logs.push({ success: false, message: `[SKIP] ${storeName} | ${day} ${bulanName} | ${tipe} — file mentah tidak ditemukan` });
          continue;
        }

        const rawValues = readSpreadsheetValues_(rawFile);
        if (!rawValues || rawValues.length === 0) {
          failCount++;
          logs.push({ success: false, message: `[FAIL] ${storeName} | ${day} ${bulanName} | ${tipe} — file kosong` });
          continue;
        }

        // Bersihkan & Tempel ke REPORT
        const reportSheet = master.report;
        const lastRowReport = reportSheet.getLastRow();
        if (lastRowReport > 0) {
          if (tipe === 'ONLINE') {
            // ONLINE: HANYA bersihkan kolom A - AT (46 kolom), JANGAN sentuh kolom AU - AX!
            reportSheet.getRange(1, 1, lastRowReport, 46).clearContent();
          } else {
            // OFFLINE: bersihkan seluruh kolom data yang ada (tidak diubah)
            const lastColReport = Math.max(reportSheet.getLastColumn(), 46);
            reportSheet.getRange(1, 1, lastRowReport, lastColReport).clearContent();
          }
        }

        let dataToPaste = [];
        if (tipe === 'OFFLINE') {
          if (rawValues.length <= 12) {
            failCount++;
            logs.push({ success: false, message: `[FAIL] ${storeName} | ${day} ${bulanName} | OFFLINE — baris < 13` });
            continue;
          }
          dataToPaste = rawValues.slice(12);
        } else {
          dataToPaste = rawValues.map(row => {
            const sliced = row.slice(0, 46);
            while (sliced.length < 46) sliced.push('');
            return sliced;
          });
        }

        reportSheet.getRange(1, 1, dataToPaste.length, dataToPaste[0].length).setValues(dataToPaste);
        SpreadsheetApp.flush();
        Utilities.sleep(350);

        // Baca hasil kolom C (SOLD) mulai baris 2 sampai baris terbawah yang berisi (0 tetap dihitung)
        const updateSheet = master.update;
        const lastRowUpdate = updateSheet.getLastRow();
        if (lastRowUpdate < 2) {
          failCount++;
          logs.push({ success: false, message: `[FAIL] ${storeName} | ${day} ${bulanName} | ${tipe} — tab UPDATE kosong` });
          continue;
        }

        const soldColRaw = updateSheet.getRange(2, 3, lastRowUpdate - 1, 1).getValues();
        let endIdx = -1;
        for (let i = soldColRaw.length - 1; i >= 0; i--) {
          const val = soldColRaw[i][0];
          if (val !== '' && val !== null && val !== undefined) {
            endIdx = i;
            break;
          }
        }

        if (endIdx === -1) {
          failCount++;
          logs.push({ success: false, message: `[FAIL] ${storeName} | ${day} ${bulanName} | ${tipe} — kolom SOLD kosong semua` });
          continue;
        }

        const soldValues = soldColRaw.slice(0, endIdx + 1);
        const targetCol = tipe === 'OFFLINE'
          ? 5 + (day - 1) * 3
          : 6 + (day - 1) * 3;

        daSheet.getRange(5, targetCol, soldValues.length, 1).setValues(soldValues);
        okCount++;
        logs.push({
          success: true,
          message: `[OK] ${storeName} | ${day} ${bulanName} | ${tipe} → ${soldValues.length} item (Kolom ${columnToLetter_(targetCol)})`
        });
      }
    }

    return { logs, okCount, failCount };
  } catch (err) {
    logs.push({ success: false, message: `[ERROR] ${storeName}: ${err.message}` });
    return { logs, okCount, failCount: failCount + 1 };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Scan 1x folder bulan ESB dan kembalikan semua file di dalamnya
 */
function listEsbFilesForMonth_(storeName, yearStr, monthIndex, tipe) {
  const esbRoot = DriveApp.getFolderById(CONFIG.ROOT_ESB_FOLDER_ID);
  const cleanTargetStore = cleanName_(storeName);

  let storeFolder = null;
  const sFolders = esbRoot.getFolders();
  while (sFolders.hasNext()) {
    const f = sFolders.next();
    const fname = f.getName();
    if (fname.toLowerCase().trim() === storeName.toLowerCase().trim() || cleanName_(fname) === cleanTargetStore) {
      storeFolder = f;
      break;
    }
  }
  if (!storeFolder) return [];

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
  if (!yearFolder) return [];

  let monthFolder = null;
  const mFolders = yearFolder.getFolders();
  while (mFolders.hasNext()) {
    const f = mFolders.next();
    if (matchesMonth_(f.getName(), monthIndex)) {
      monthFolder = f;
      break;
    }
  }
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

  const list = [];
  const files = targetFolder.getFiles();
  while (files.hasNext()) {
    list.push(files.next());
  }
  return list;
}

function findFileByDayFromList_(fileList, day) {
  if (!fileList || fileList.length === 0) return null;
  const dayRegex = new RegExp(`[-_\\s]0?${day}(\\D|$)`);
  for (const file of fileList) {
    const baseName = file.getName().replace(/\.(xlsx|xls|csv)$/i, '').trim();
    if (dayRegex.test(baseName) || baseName.endsWith(` ${day}`) || baseName.endsWith(`-${day}`)) {
      return file;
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

function readSpreadsheetValues_(file) {
  const mime = file.getMimeType();
  if (mime === MimeType.GOOGLE_SHEETS) {
    return SpreadsheetApp.openById(file.getId()).getSheets()[0].getDataRange().getValues();
  }
  const blob = file.getBlob();
  const tempFile = Drive.Files.insert(
    { title: 'TEMP_ESB_' + file.getName(), mimeType: MimeType.GOOGLE_SHEETS },
    blob
  );
  try {
    return SpreadsheetApp.openById(tempFile.id).getSheets()[0].getDataRange().getValues();
  } finally {
    Drive.Files.remove(tempFile.id);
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