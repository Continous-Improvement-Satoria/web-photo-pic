const SHEET_LIMA = 'LIMA_MENIT';
const LM_HEADERS_ = [
  'LIMA_ID',
  'TIMESTAMP',
  'UPDATED_AT',
  'PLANT',
  'AREA_ID',
  'AREA_NAME',
  'ZONE_ID',
  'ZONE_NAME',
  'KEGIATAN'
];
const LM_DEFAULT_ITEMS_ = [
  'Zona kerja bebas dari barang tidak diperlukan',
  'Tools & perlengkapan kembali ke tempatnya',
  'Lantai dibersihkan',
  'Jalur & akses fasilitas bebas hambatan',
  'Sampah & sisa material dibuang pada tempatnya'
];

function lmDefaultItems_() {
  return LM_DEFAULT_ITEMS_.map((kegiatan, i) => ({
    id: 'DEFAULT-' + (i + 1),
    kegiatan: kegiatan,
    updatedAt: 0
  }));
}

function lmMergeDefaults_(items) {
  const out = lmDefaultItems_();
  const seen = {};
  out.forEach(it => { seen[it.kegiatan.toLowerCase().trim()] = true; });
  (items || []).forEach(it => {
    const key = String(it.kegiatan || '').toLowerCase().trim();
    if (!key || seen[key]) return;
    seen[key] = true;
    out.push(it);
  });
  return out;
}

function getLimaMenitList() {
  const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_LIMA);
  if (!sheet || sheet.getLastRow() < 2) return [];
  validateLimaMenitHeaders_(sheet);
  const range = sheet.getRange(1, 1, sheet.getLastRow(), LM_HEADERS_.length);
  const rows = range.getValues();
  rows.shift();
  return rows.map(r => ({
    id: String(r[0] || ''),
    timestamp: lmTime_(r[1]),
    updatedAt: lmTime_(r[2]),
    plant: String(r[3] || ''),
    areaId: String(r[4] || ''),
    areaName: String(r[5] || ''),
    zoneId: String(r[6] || ''),
    zoneName: String(r[7] || ''),
    kegiatan: String(r[8] || '')
  })).filter(x => x.id);
}

function getZoneLimaMenit_(zoneId) {
  const key = String(zoneId || '').trim();
  if (!key) return lmDefaultItems_();
  try {
    const saved = getLimaMenitList()
      .filter(it => String(it.zoneId || '').trim() === key)
      .sort((a, b) => (a.updatedAt || 0) - (b.updatedAt || 0))
      .map(it => ({
        id: it.id,
        kegiatan: it.kegiatan,
        updatedAt: it.updatedAt
      }));
    return lmMergeDefaults_(saved);
  } catch (e) {
    console.warn('Kegiatan 5 menit zona ' + key + ' tidak dapat dimuat: ' + (e && e.message ? e.message : e));
    return lmDefaultItems_();
  }
}

function getAreaLimaMenit_(areaId) {
  const key = String(areaId || '').trim();
  if (!key) return lmDefaultItems_();
  try {
    const saved = getLimaMenitList()
      .filter(it => String(it.areaId || '').trim() === key)
      .sort((a, b) => (a.updatedAt || 0) - (b.updatedAt || 0))
      .map(it => ({
        id: it.id,
        kegiatan: it.kegiatan,
        updatedAt: it.updatedAt
      }));
    return lmMergeDefaults_(saved);
  } catch (e) {
    console.warn('Kegiatan 5 menit area ' + key + ' tidak dapat dimuat: ' + (e && e.message ? e.message : e));
    return lmDefaultItems_();
  }
}

function saveLimaMenitBatch(payload) {
  const head = validateLimaMenitHead_(payload);
  const items = validateLimaMenitItems_(payload.items);
  const sheet = ensureLimaMenitSheet_();
  const now = new Date();
  const rows = items.map(it => [
    Utilities.getUuid(), now, now, head.plantName, head.areaId, head.areaName,
    head.zoneId, head.zoneName, it.kegiatan
  ]);
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, LM_HEADERS_.length).setValues(rows);
  return { success: true, count: rows.length, message: rows.length + ' kegiatan 5 menit berhasil disimpan.' };
}

function updateLimaMenitItem(payload) {
  const id = String(payload.id || '').trim();
  if (!id) throw new Error('ID kegiatan tidak valid.');
  const items = validateLimaMenitItems_([{ kegiatan: payload.kegiatan }]);
  const item = items[0];
  const sheet = ensureLimaMenitSheet_();
  const row = findLimaMenitRow_(sheet, id);
  sheet.getRange(row, 3).setValue(new Date());
  sheet.getRange(row, 9).setValue(item.kegiatan);
  return { success: true, message: 'Kegiatan 5 menit berhasil diperbarui.' };
}

function deleteLimaMenitItem(id) {
  const key = String(id || '').trim();
  if (!key) throw new Error('ID kegiatan tidak valid.');
  const sheet = ensureLimaMenitSheet_();
  const row = findLimaMenitRow_(sheet, key);
  sheet.deleteRow(row);
  return { success: true, message: 'Kegiatan 5 menit berhasil dihapus.' };
}

function setupLimaMenitHeaders() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(SHEET_LIMA);
  if (!sheet) sheet = ss.insertSheet(SHEET_LIMA);
  if (sheet.getLastRow() > 1) {
    throw new Error('Sheet LIMA_MENIT sudah berisi data. Backup lalu kosongkan dulu sebelum menjalankan setupLimaMenitHeaders().');
  }
  if (sheet.getLastRow() > 0) {
    const first = sheet.getRange(1, 1, 1, Math.max(sheet.getMaxColumns(), LM_HEADERS_.length)).getDisplayValues()[0];
    if (first.some(v => String(v).trim() !== '')) {
      const matches = LM_HEADERS_.every((h, i) => String(first[i] || '').trim() === h);
      if (matches) {
        Logger.log('Header LIMA_MENIT sudah sesuai.');
        return;
      }
      throw new Error('Baris pertama sheet LIMA_MENIT berisi data lain. Backup lalu kosongkan dulu sebelum menjalankan setupLimaMenitHeaders().');
    }
  }
  writeLimaMenitHeaders_(sheet);
  Logger.log('Header LIMA_MENIT siap.');
}

function ensureLimaMenitSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(SHEET_LIMA);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_LIMA);
    writeLimaMenitHeaders_(sheet);
    return sheet;
  }
  if (sheet.getLastRow() === 0) {
    writeLimaMenitHeaders_(sheet);
    return sheet;
  }
  validateLimaMenitHeaders_(sheet);
  return sheet;
}

function writeLimaMenitHeaders_(sheet) {
  if (sheet.getMaxColumns() < LM_HEADERS_.length) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), LM_HEADERS_.length - sheet.getMaxColumns());
  }
  const range = sheet.getRange(1, 1, 1, LM_HEADERS_.length);
  range.setValues([LM_HEADERS_]);
  range.setBackground('#17365D').setFontColor('#FFFFFF').setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
  sheet.setFrozenRows(1);
  sheet.setRowHeight(1, 42);
  sheet.setColumnWidths(1, LM_HEADERS_.length, 140);
  sheet.setColumnWidth(1, 280);
  sheet.setColumnWidth(2, 165);
  sheet.setColumnWidth(3, 165);
  sheet.setColumnWidth(5, 100);
  sheet.setColumnWidth(6, 200);
  sheet.setColumnWidth(7, 110);
  sheet.setColumnWidth(8, 240);
  sheet.setColumnWidth(9, 520);
  SpreadsheetApp.flush();
}

function validateLimaMenitHeaders_(sheet) {
  if (sheet.getMaxColumns() < LM_HEADERS_.length) {
    throw new Error('Kolom LIMA_MENIT kurang dari A-I. Backup spreadsheet lalu jalankan setupLimaMenitHeaders().');
  }
  const actual = sheet.getRange(1, 1, 1, LM_HEADERS_.length).getDisplayValues()[0];
  const errors = LM_HEADERS_.filter((wanted, i) => String(actual[i] || '').trim() !== wanted);
  if (errors.length) {
    throw new Error('Header LIMA_MENIT belum sesuai: ' + errors.join(', ') + '. Backup spreadsheet lalu jalankan setupLimaMenitHeaders().');
  }
}

function validateLimaMenitHead_(payload) {
  const required = ['plantName', 'areaId', 'areaName', 'zoneId', 'zoneName'];
  required.forEach(k => {
    if (!payload[k] || String(payload[k]).trim() === '') throw new Error('Field wajib belum lengkap: ' + k);
  });
  return {
    plantName: String(payload.plantName).trim(),
    areaId: String(payload.areaId).trim(),
    areaName: String(payload.areaName).trim(),
    zoneId: String(payload.zoneId).trim(),
    zoneName: String(payload.zoneName).trim()
  };
}

function validateLimaMenitItems_(items) {
  const list = Array.isArray(items) ? items : [];
  const out = [];
  list.forEach(it => {
    const kegiatan = String(it && it.kegiatan || '').trim();
    if (!kegiatan) return;
    if (kegiatan.length > 1000) throw new Error('Kegiatan maksimal 1000 karakter.');
    out.push({ kegiatan: kegiatan });
  });
  if (!out.length) throw new Error('Isi minimal satu kegiatan 5 menit.');
  return out;
}

function findLimaMenitRow_(sheet, id) {
  const last = sheet.getLastRow();
  if (last < 2) throw new Error('Kegiatan 5 menit tidak ditemukan.');
  const ids = sheet.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0] || '').trim() === id) return i + 2;
  }
  throw new Error('Kegiatan 5 menit tidak ditemukan atau sudah dihapus.');
}

function lmTime_(value) {
  if (value instanceof Date) return value.getTime();
  const t = new Date(value).getTime();
  return isNaN(t) ? 0 : t;
}
