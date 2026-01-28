/**
 * Db helper: safe header-based read/write into sheets.
 */
var Db = (function() {
  function ss() {
    try {
      const active = SpreadsheetApp.getActiveSpreadsheet();
      if (active) return active;
    } catch (e) {}
    const id = PropertiesService.getScriptProperties().getProperty('DB_SPREADSHEET_ID');
    if (!id) throw new Error('DB_SPREADSHEET_ID não definido e script não está vinculado à planilha.');
    return SpreadsheetApp.openById(id);
  }

  function ws(name) {
    const sheet = ss().getSheetByName(name);
    if (!sheet) throw new Error('Aba não encontrada: ' + name);
    return sheet;
  }

  function ensureSheet_(spreadsheet, name) {
    return spreadsheet.getSheetByName(name) || spreadsheet.insertSheet(name);
  }

  function ensureHeaderRow_(sheet, headers) {
    const range = sheet.getRange(1,1,1,headers.length);
    const cur = range.getValues()[0];
    let same = true;
    for (let i=0;i<headers.length;i++) {
      if ((cur[i] || '').toString().trim() !== headers[i]) { same = false; break; }
    }
    if (!same) {
      sheet.getRange(1,1,1,headers.length).setValues([headers]);
      sheet.setFrozenRows(1);
    }
  }

  function headerMap_(sheet) {
    const headers = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0].map(String);
    const map = {};
    headers.forEach((h,i) => map[h] = i);
    return { headers: headers, map: map };
  }

  function readObjects_(sheet) {
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow < 2) return [];
    const { headers } = headerMap_(sheet);
    const values = sheet.getRange(2,1,lastRow-1,lastCol).getValues();
    return values.map(row => {
      const obj = {};
      headers.forEach((h,i) => obj[h] = row[i]);
      return obj;
    });
  }

  function appendObject_(sheet, obj) {
    const { headers } = headerMap_(sheet);
    const row = headers.map(h => (obj[h] !== undefined ? obj[h] : ''));
    sheet.appendRow(row);
  }

  function findRowById_(sheet, idFieldHeader, idValue) {
    const { headers, map } = headerMap_(sheet);
    const idx = map[idFieldHeader];
    if (idx === undefined) throw new Error('Cabeçalho de ID não encontrado: ' + idFieldHeader);
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return null;
    const ids = sheet.getRange(2, idx+1, lastRow-1, 1).getValues();
    for (let r=0; r<ids.length; r++) {
      if (String(ids[r][0]) === String(idValue)) return r + 2;
    }
    return null;
  }

  function updateObjectById_(sheet, idFieldHeader, obj) {
    const rowNum = findRowById_(sheet, idFieldHeader, obj[idFieldHeader]);
    if (!rowNum) throw new Error('Registro não encontrado: ' + obj[idFieldHeader]);
    const { headers } = headerMap_(sheet);
    const row = headers.map(h => (obj[h] !== undefined ? obj[h] : ''));
    sheet.getRange(rowNum, 1, 1, headers.length).setValues([row]);
    return rowNum;
  }

  function overwriteObjects_(sheet, objects) {
    const { headers } = headerMap_(sheet);
    sheet.getRange(2,1,Math.max(sheet.getMaxRows()-1,1),headers.length).clearContent();
    if (!objects.length) return;
    const values = objects.map(o => headers.map(h => (o[h] !== undefined ? o[h] : '')));
    sheet.getRange(2,1,values.length,headers.length).setValues(values);
  }

  function nowIso_() {
    return new Date().toISOString();
  }

  function newId_(prefix) {
    const rand = Math.random().toString(36).slice(2,8).toUpperCase();
    const ts = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMddHHmmss");
    return prefix + '_' + ts + '_' + rand;
  }

  return {
    ss: ss,
    ws: ws,
    ensureSheet_: ensureSheet_,
    ensureHeaderRow_: ensureHeaderRow_,
    headerMap_: headerMap_,
    readObjects_: readObjects_,
    appendObject_: appendObject_,
    findRowById_: findRowById_,
    updateObjectById_: updateObjectById_,
    overwriteObjects_: overwriteObjects_,
    nowIso_: nowIso_,
    newId_: newId_
  };
})();