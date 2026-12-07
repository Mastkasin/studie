// ==================== CONFIG ====================
const TIMEZONE = 'Europe/Brussels';
const LOG_SHEET_NAME = 'Log';
const EXCLUDE_REPLACEMENT_LESSONS = true; // Zet op false om "LES Nederlands" enz. mee te tellen als studie
const CACHE_KEY = 'hhc_studie_stats_v4';

const DUTCH_MONTHS = {
  JANUARI: 1, FEBRUARI: 2, MAART: 3, APRIL: 4, MEI: 5, JUNI: 6,
  JULI: 7, AUGUSTUS: 8, SEPTEMBER: 9, OKTOBER: 10, NOVEMBER: 11, DECEMBER: 12
};

function getSourceFileId_() {
  const id = PropertiesService
    .getScriptProperties()
    .getProperty('SOURCE_FILE_ID');
  if (!id) {
    throw new Error('SOURCE_FILE_ID is missing from Script Properties.');
  }
  return id;
}

function getHistoricalFolderId_() {
  const id = PropertiesService
    .getScriptProperties()
    .getProperty('HISTORICAL_FOLDER_ID');
  if (!id) {
    throw new Error('HISTORICAL_FOLDER_ID is missing from Script Properties.');
  }
  return id;
}

// ==================== 1. DAILY SYNC ====================
function syncDailyExcel() {
  const parsed = parseDriveFile_(getSourceFileId_(), '');

  if (!parsed.foundHeader) {
    Logger.log('Bestand is nog niet ingevuld (geen Klas / LKR tabel gevonden) — overgeslagen.');
    return;
  }

  if (parsed.records.length === 0) {
    Logger.log('Geen leswijzigingen ingevuld voor ' + parsed.dateIso + ' — overgeslagen.');
    return;
  }

  upsertLogRows_(parsed.dateIso, parsed.records);
  clearCacheForDate_(parsed.dateIso);
  Logger.log(`Synced ${parsed.records.length} rows for ${parsed.dateIso}`);
}

// ==================== 1B. SAFE HISTORICAL IMPORT ====================
/**
 * Importeert alle oude .xlsx of Google Sheets bestanden uit de map
 * die ingesteld staat bij Script Property HISTORICAL_FOLDER_ID.
 * Veilig om meerdere keren uit te voeren: bestaande dagen worden netjes bijgewerkt,
 * andere dagen blijven onaangeroerd.
 */
function importHistoricalFiles() {
  const folderId = getHistoricalFolderId_();
  const files = listFilesInFolder_(folderId);

  if (files.length === 0) {
    Logger.log('Geen bestanden gevonden in de historiek-map.');
    return;
  }

  let importedCount = 0;
  let skippedCount = 0;
  const importedDates = [];

  for (const file of files) {
    const isSpreadsheetOrShortcut =
      file.mimeType === MimeType.GOOGLE_SHEETS ||
      file.mimeType === 'application/vnd.google-apps.shortcut' ||
      file.mimeType === 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' ||
      file.mimeType === 'application/vnd.ms-excel' ||
      /\.xlsx?$/i.test(file.name || '');

    if (!isSpreadsheetOrShortcut) {
      Logger.log(`Overgeslagen (geen Excel/Sheet): ${file.name}`);
      skippedCount++;
      continue;
    }

    try {
      const parsed = parseDriveFile_(file.id, file.name);
      if (!parsed.foundHeader || parsed.records.length === 0) {
        Logger.log(`Overgeslagen (leeg of geen Klas/LKR tabel): ${file.name}`);
        skippedCount++;
        continue;
      }

      upsertLogRows_(parsed.dateIso, parsed.records);
      importedDates.push(parsed.dateIso);
      importedCount++;
      Logger.log(`Geïmporteerd: "${file.name}" -> ${parsed.dateIso} (${parsed.records.length} rijen)`);
    } catch (err) {
      Logger.log(`Fout bij "${file.name}": ${err.message}`);
      skippedCount++;
    }
  }

  const cache = CacheService.getScriptCache();
  cache.remove(CACHE_KEY);
  for (const d of importedDates) {
    cache.remove(`${CACHE_KEY}_date_${d}`);
  }

  Logger.log(`Historiek import voltooid: ${importedCount} bestand(en) geïmporteerd, ${skippedCount} overgeslagen.`);
}

function listFilesInFolder_(folderId) {
  const allFiles = [];
  let pageToken = null;

  do {
    const res = Drive.Files.list({
      q: `'${folderId}' in parents and trashed = false`,
      fields: 'nextPageToken, files(id, name, mimeType, shortcutDetails)',
      supportsAllDrives: true,
      includeItemsFromAllDrives: true,
      pageSize: 100,
      pageToken: pageToken || undefined
    });
    if (res.files && res.files.length) {
      allFiles.push(...res.files);
    }
    pageToken = res.nextPageToken;
  } while (pageToken);

  return allFiles;
}

function parseDriveFile_(fileId, fallbackFileName) {
  const target = resolveShortcut_(fileId);
  let tempId = null;

  try {
    let ssToRead;
    if (target.mimeType === MimeType.GOOGLE_SHEETS) {
      ssToRead = SpreadsheetApp.openById(target.id);
    } else {
      // Converteer .xlsx tijdelijk naar Google Sheets via Drive API v3
      const copy = Drive.Files.copy(
        { name: 'TEMP_HHC_PARSE_' + Date.now(), mimeType: MimeType.GOOGLE_SHEETS },
        target.id,
        { supportsAllDrives: true }
      );
      tempId = copy.id;
      ssToRead = SpreadsheetApp.openById(tempId);
    }

    const fileNameForFallback = fallbackFileName || target.name || '';
    for (const sheet of ssToRead.getSheets()) {
      const rows = sheet.getDataRange().getDisplayValues();
      const attempt = parseHhcSheet_(rows, fileNameForFallback);
      if (attempt.foundHeader) {
        return attempt;
      }
    }

    return { foundHeader: false, dateIso: null, records: [] };
  } finally {
    if (tempId) {
      DriveApp.getFileById(tempId).setTrashed(true);
    }
  }
}

function resolveShortcut_(fileId) {
  const meta = Drive.Files.get(fileId, {
    fields: 'id,name,mimeType,shortcutDetails',
    supportsAllDrives: true
  });
  if (meta.mimeType === 'application/vnd.google-apps.shortcut' && meta.shortcutDetails) {
    return {
      id: meta.shortcutDetails.targetId,
      name: meta.name,
      mimeType: meta.shortcutDetails.targetMimeType
    };
  }
  return { id: meta.id, name: meta.name, mimeType: meta.mimeType };
}

function parseHhcSheet_(rows, fallbackFileName) {
  let rawDateText = '';
  let headerIdx = -1;

  for (let i = 0; i < rows.length; i++) {
    const colA = (rows[i][0] || '').trim();
    const colB = (rows[i][1] || '').trim().toLowerCase();
    const colH = (rows[i][7] || '').trim().toUpperCase();

    if (!rawDateText && headerIdx === -1) {
      const upperA = colA.toUpperCase();
      if (Object.keys(DUTCH_MONTHS).some(m => upperA.includes(m))) {
        rawDateText = colA;
      }
    }
    if (colB === 'klas' && colH === 'LKR') {
      headerIdx = i;
      break;
    }
  }

  // Bestand nog niet ingevuld: netjes afsluiten zonder foutmelding
  if (headerIdx === -1) {
    return { foundHeader: false, dateIso: null, records: [] };
  }

  const dateIso = parseDutchDate_(rawDateText, fallbackFileName);
  const records = [];
  let currentHour = '';

  for (let i = headerIdx + 1; i < rows.length; i++) {
    const r = rows[i];
    const colA = (r[0] || '').trim();
    if (/GELIEVE|OPDRACHTEN/i.test(colA)) break;

    const hrMatch = colA.match(/^(\d+)(ste|de|e)$/i);
    if (hrMatch) currentHour = hrMatch[1];

    const klasRaw = (r[1] || '').trim();
    const lokaal = (r[2] || '').trim();
    const studie = (r[3] || '').trim();
    const lkr = (r[7] || '').trim().toUpperCase();
    const opgave = (r[8] || '').trim();

    if (!klasRaw && !lkr) continue;

    const klassen = klasRaw ? expandClasses_(klasRaw) : [];
    const isReplacement = /^LES\s/i.test(studie);

    records.push([
      dateIso,
      currentHour,
      klasRaw,
      klassen.join(','),
      lokaal,
      studie,
      lkr,
      opgave,
      isReplacement ? 'TRUE' : 'FALSE'
    ]);
  }

  return { foundHeader: true, dateIso, records };
}

function parseDutchDate_(text, fallbackText) {
  const now = new Date();
  const todayIso = Utilities.formatDate(now, TIMEZONE, 'yyyy-MM-dd');
  const currentYear = parseInt(Utilities.formatDate(now, TIMEZONE, 'yyyy'), 10);
  const currentMonth = parseInt(Utilities.formatDate(now, TIMEZONE, 'M'), 10);

  const primary = String(text || '').toUpperCase();
  const fallback = String(fallbackText || '').toUpperCase();

  let match = primary.match(/(\d{1,2})\s+([A-Z]+)(?:\s+(20\d{2}))?/);
  if (!match || !DUTCH_MONTHS[match[2]]) {
    match = fallback.match(/(\d{1,2})\s+([A-Z]+)(?:\s+(20\d{2}))?/);
  }
  if (!match || !DUTCH_MONTHS[match[2]]) return todayIso;

  const day = parseInt(match[1], 10);
  const month = DUTCH_MONTHS[match[2]];
  let year;

  if (match[3]) {
    year = parseInt(match[3], 10);
  } else {
    const fallbackYearMatch = fallback.match(/\b(20\d{2})\b/);
    if (fallbackYearMatch) {
      year = parseInt(fallbackYearMatch[1], 10);
    } else {
      year = currentYear;
      if (month === 1 && currentMonth === 12) {
        year += 1;
      } else if (month > currentMonth + 1) {
        year -= 1;
      }
    }
  }

  return `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
}

function expandClasses_(raw) {
  const parts = raw.toUpperCase().split(/[\/,&+]/).map(s => s.trim()).filter(Boolean);
  const out = [];
  let currentGrade = '';
  for (const p of parts) {
    const m = p.match(/^(\d+)(.*)$/);
    if (m) {
      currentGrade = m[1];
      out.push(p);
    } else {
      out.push(currentGrade + p);
    }
  }
  return out;
}

function getOrCreateLogSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(LOG_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(LOG_SHEET_NAME);
    sh.appendRow(['Date', 'Lesuur', 'KlasRaw', 'Klassen', 'Lokaal', 'Studielokaal', 'LKR', 'Opgave', 'IsReplacement']);
    sh.getRange('A:A').setNumberFormat('@');
    sh.setFrozenRows(1);
  }
  return sh;
}

function upsertLogRows_(dateIso, newRows) {
  const sh = getOrCreateLogSheet_();
  const lastRow = sh.getLastRow();
  let kept = [];

  if (lastRow > 1) {
    const existing = sh.getRange(2, 1, lastRow - 1, 9).getValues();
    kept = existing
      .filter(r => {
        const d = normalizeDateCell_(r[0]);
        return d && d !== dateIso;
      })
      .map(r => [normalizeDateCell_(r[0]), ...r.slice(1)]);
    sh.getRange(2, 1, lastRow - 1, 9).clearContent();
  }

  const combined = kept.concat(newRows).sort((a, b) => {
    const dateCmp = String(a[0]).localeCompare(String(b[0]));
    if (dateCmp !== 0) return dateCmp;
    return (parseInt(a[1], 10) || 0) - (parseInt(b[1], 10) || 0);
  });

  if (combined.length > 0) {
    sh.getRange(2, 1, combined.length, 9).setValues(combined);
  }
}

function clearCacheForDate_(dateIso) {
  const cache = CacheService.getScriptCache();
  cache.remove(CACHE_KEY);
  if (dateIso) {
    cache.remove(`${CACHE_KEY}_date_${dateIso}`);
  }
}

function normalizeDateCell_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, TIMEZONE, 'yyyy-MM-dd');
  }
  return String(val || '').trim();
}

// ==================== 2. JSON API FOR GITHUB PAGES ====================
function doGet(e) {
  const rawDate = e && e.parameter && e.parameter.date ? String(e.parameter.date).trim() : '';
  const requestedDate = /^\d{4}-\d{2}-\d{2}$/.test(rawDate) ? rawDate : '';
  const cacheKey = requestedDate ? `${CACHE_KEY}_date_${requestedDate}` : CACHE_KEY;

  const cache = CacheService.getScriptCache();
  const cached = cache.get(cacheKey);
  if (cached) {
    return ContentService.createTextOutput(cached).setMimeType(ContentService.MimeType.JSON);
  }

  const payload = buildStatsPayload_(requestedDate);
  const json = JSON.stringify(payload);
  try {
    cache.put(cacheKey, json, 300); // Cache voor 5 minuten
  } catch (err) {
    Logger.log('Cache overgeslagen (payload te groot): ' + err);
  }

  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function buildStatsPayload_(requestedDate) {
  const sh = getOrCreateLogSheet_();
  const lastRow = sh.getLastRow();
  const nowIso = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd');

  if (lastRow <= 1) {
    return {
      updatedAt: new Date().toISOString(),
      latestDate: nowIso,
      selectedDate: requestedDate || nowIso,
      hasDataForSelectedDate: false,
      availableDates: [],
      labels: {},
      periods: {}
    };
  }

  const data = sh.getRange(2, 1, lastRow - 1, 9).getValues().map(r => ({
    date: normalizeDateCell_(r[0]),
    klassen: String(r[3] || '').split(',').map(s => s.trim()).filter(Boolean),
    lokaal: String(r[4] || '').trim(),
    studielokaal: String(r[5] || '').trim(),
    lkr: String(r[6] || '').trim().toUpperCase(),
    isReplacement: String(r[8]).toUpperCase() === 'TRUE'
  })).filter(r => /^\d{4}-\d{2}-\d{2}$/.test(r.date));

  const uniqueDates = [...new Set(data.map(d => d.date))].sort();
  const latestDate = uniqueDates[uniqueDates.length - 1] || nowIso;
  const selectedDate = requestedDate || latestDate;
  const hasDataForSelectedDate = uniqueDates.includes(selectedDate);

  const targetWeek = getMondayKey_(selectedDate);
  const targetMonth = selectedDate.slice(0, 7);
  const targetSchoolYear = getSchoolYear_(selectedDate);

  return {
    updatedAt: new Date().toISOString(),
    latestDate,
    selectedDate,
    hasDataForSelectedDate,
    availableDates: uniqueDates.slice().reverse(), // nieuwste bovenaan
    labels: {
      day: selectedDate,
      week: `Week van ${targetWeek}`,
      month: targetMonth,
      year: `Schooljaar ${targetSchoolYear}`
    },
    periods: {
      day: aggregate_(data.filter(r => r.date === selectedDate)),
      week: aggregate_(data.filter(r => getMondayKey_(r.date) === targetWeek)),
      month: aggregate_(data.filter(r => r.date.slice(0, 7) === targetMonth)),
      year: aggregate_(data.filter(r => getSchoolYear_(r.date) === targetSchoolYear))
    }
  };
}

/**
 * Bepaalt het exacte studielokaal:
 * Refter, OLC, Studio, Naar huis, of het echte lokaalnummer (bv. A205, E002).
 */
function resolveRoom_(rawStudie, rawLokaal) {
  const s = String(rawStudie || '').trim();
  const sLow = s.toLowerCase();
  const lok = String(rawLokaal || '').trim().toUpperCase();

  // 1. Bekende locaties op HHC
  if (sLow.includes('refter')) return 'Refter';
  if (sLow.includes('olc')) return 'OLC';
  if (sLow.includes('studio')) return 'Studio';
  if (sLow.includes('huis')) return 'Naar huis';
  if (sLow.includes('speelplaats')) return 'Speelplaats';

  // 2. Expliciet lokaalnummer in Studielokaal (bv. "naar A205")
  const explicitRoom = s.toUpperCase().match(/\b([A-Z]\d{3}[A-Z]?)\b/);
  if (explicitRoom) return explicitRoom[1];

  // 3. Leeg of "Lln alleen in de klas" -> gebruik het gewone lokaal (bv. A205)
  if (!s || sLow.includes('alleen') || sLow.includes('klas')) {
    return lok || 'In de klas';
  }

  // 4. Andere vermelding netjes opschonen (bv. "naar bib" -> "Bib")
  const cleaned = s.replace(/^naar\s+/i, '').trim();
  if (cleaned) {
    return cleaned.charAt(0).toUpperCase() + cleaned.slice(1);
  }
  return lok || 'Onbekend';
}

function aggregate_(rows) {
  const classCounts = {};
  const gradeCounts = {};
  const teacherHours = {};
  const teacherDays = {};
  const classDayMap = {};
  const roomMap = {};
  const classRoomMap = {}; // { "1A": { "Refter": 3, "E003": 1 } }
  let totalStudieHours = 0;

  for (const r of rows) {
    if (r.lkr) {
      teacherHours[r.lkr] = (teacherHours[r.lkr] || 0) + 1;
      if (!teacherDays[r.lkr]) teacherDays[r.lkr] = new Set();
      teacherDays[r.lkr].add(r.date);
    }

    if (!(EXCLUDE_REPLACEMENT_LESSONS && r.isReplacement)) {
      const roomName = resolveRoom_(r.studielokaal, r.lokaal);

      for (const k of r.klassen) {
        classCounts[k] = (classCounts[k] || 0) + 1;
        totalStudieHours += 1;

        const cdKey = `${k}||${r.date}`;
        classDayMap[cdKey] = (classDayMap[cdKey] || 0) + 1;

        roomMap[roomName] = (roomMap[roomName] || 0) + 1;

        if (!classRoomMap[k]) classRoomMap[k] = {};
        classRoomMap[k][roomName] = (classRoomMap[k][roomName] || 0) + 1;

        const gradeMatch = k.match(/^(\d)/);
        if (gradeMatch) {
          const g = gradeMatch[1] + 'e jaar';
          gradeCounts[g] = (gradeCounts[g] || 0) + 1;
        }
      }
    }
  }

  const sortDesc = obj => Object.entries(obj)
    .map(([name, hours]) => ({ name, hours }))
    .sort((a, b) => b.hours - a.hours || a.name.localeCompare(b.name));

  const teachers = Object.entries(teacherHours)
    .map(([name, hours]) => ({ name, hours, days: teacherDays[name].size }))
    .sort((a, b) => b.hours - a.hours || a.name.localeCompare(b.name));

  const recordDays = Object.entries(classDayMap)
    .map(([key, hours]) => {
      const [name, date] = key.split('||');
      return { name, date, hours };
    })
    .sort((a, b) => b.hours - a.hours || b.date.localeCompare(a.date) || a.name.localeCompare(b.name))
    .slice(0, 15);

  const rooms = sortDesc(roomMap);

  const classRooms = Object.entries(classRoomMap)
    .map(([name, rMap]) => {
      const list = sortDesc(rMap);
      const total = list.reduce((sum, item) => sum + item.hours, 0);
      return { name, total, rooms: list };
    })
    .sort((a, b) => b.total - a.total || a.name.localeCompare(b.name));

  return {
    totalStudieHours,
    totalDaysLogged: new Set(rows.map(r => r.date)).size,
    classes: sortDesc(classCounts),
    teachers,
    recordDays,
    rooms,
    classRooms,
    grades: sortDesc(gradeCounts)
  };
}

function getMondayKey_(dateStr) {
  const [y, m, d] = dateStr.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d));
  const day = dt.getUTCDay();
  dt.setUTCDate(dt.getUTCDate() + (day === 0 ? -6 : 1 - day));
  return dt.toISOString().slice(0, 10);
}

function getSchoolYear_(dateStr) {
  const [y, m] = dateStr.split('-').map(Number);
  const start = m >= 9 ? y : y - 1;
  return `${start}-${start + 1}`;
}