const PIC_ORDER_HEADER_ = 'PIC_ORDER';

function picOrderHeaderKey_(name) {
  return String(name).toUpperCase().replace(/[^A-Z0-9]/g, '');
}

function picOrderLocate_(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol < 1) return -1;
  const headers = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
  const hm = hmap_(headers);
  const idx = hm[picOrderHeaderKey_(PIC_ORDER_HEADER_)];
  return idx === undefined ? -1 : idx;
}

function picOrderEnsureColumn_(sheet) {
  let idx = picOrderLocate_(sheet);
  if (idx >= 0) return idx;
  const col = sheet.getLastColumn() + 1;
  if (sheet.getMaxColumns() < col) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), col - sheet.getMaxColumns());
  }
  sheet.getRange(1, col)
    .setValue(PIC_ORDER_HEADER_)
    .setBackground('#17365D')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrap(true);
  sheet.setColumnWidth(col, 95);
  return col - 1;
}

function picOrderParse_(value) {
  if (value === '' || value === null || value === undefined) return null;
  const n = Number(value);
  return isFinite(n) && n >= 0 ? n : null;
}

function picOrderReadMap_(sheet) {
  const idx = picOrderLocate_(sheet);
  const lastRow = sheet.getLastRow();
  if (idx < 0 || lastRow < 2) return {};
  const values = sheet.getRange(2, idx + 1, lastRow - 1, 1).getValues();
  const map = {};
  for (let i = 0; i < values.length; i++) {
    map[i + 2] = picOrderParse_(values[i][0]);
  }
  return map;
}

function picOrderAttachPics_(pics) {
  if (!Array.isArray(pics) || !pics.length) return pics;
  try {
    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_SUB);
    const map = sheet ? picOrderReadMap_(sheet) : {};
    pics.forEach(p => {
      const order = map[p.row];
      p.order = order === undefined ? null : order;
    });
  } catch (e) {
    pics.forEach(p => { p.order = null; });
    console.warn('Urutan PIC tidak dapat dibaca: ' + (e && e.message ? e.message : e));
  }
  return pics;
}

function picOrderCompare_(a, b) {
  const ao = typeof a.order === 'number' ? a.order : null;
  const bo = typeof b.order === 'number' ? b.order : null;
  if (ao !== null && bo !== null && ao !== bo) return ao - bo;
  if ((ao === null) !== (bo === null)) return ao === null ? 1 : -1;
  return a.ts - b.ts;
}

function picOrderClear_(sheet, row) {
  const idx = picOrderLocate_(sheet);
  if (idx < 0) return;
  sheet.getRange(row, idx + 1).setValue('');
}

function updateBoardPicOrder(payload) {
  const sheet = picSheet_();
  const list = Array.isArray(payload && payload.orders) ? payload.orders : [];
  if (!list.length) throw new Error('Urutan PIC kosong.');
  if (list.length > 500) throw new Error('Terlalu banyak data urutan.');
  const lastRow = sheet.getLastRow();
  const seen = {};
  const updates = list.map(item => {
    const row = parseInt(item && item.row, 10);
    const order = Number(item && item.order);
    if (!row || row < 2 || row > lastRow) throw new Error('Baris data tidak valid.');
    if (!isFinite(order) || order < 1) throw new Error('Nilai urutan tidak valid.');
    if (seen[row]) throw new Error('Baris data duplikat.');
    seen[row] = true;
    return { row: row, order: Math.round(order) };
  });
  const idx = picOrderEnsureColumn_(sheet);
  const values = sheet.getRange(2, idx + 1, lastRow - 1, 1).getValues();
  updates.forEach(item => { values[item.row - 2][0] = item.order; });
  sheet.getRange(2, idx + 1, lastRow - 1, 1).setValues(values);
  SpreadsheetApp.flush();
  return { success: true, updated: updates.length };
}
