/**
 * Conector de Google Drive — Control de Entradas y Salidas Escolares
 *
 * Carpeta destino en Google Drive: App/
 * ID de carpeta: 1Y4ES6_FPgMZnnJX2IdqowYd8InkOGE5x
 *
 * Qué hace este script automáticamente:
 * 1. Crea (o reutiliza) una Hoja de Cálculo llamada "Registro de Entradas y Salidas"
 *    directamente dentro de tu carpeta App/ en Google Drive.
 * 2. Crea (o reutiliza) una subcarpeta "Firmas" dentro de App/ y guarda cada firma
 *    táctil en formato PNG, enlazándola directamente en la fila correspondiente.
 * 3. Actualiza un archivo CSV mensual (entradas-salidas-AAAA-MM.csv) dentro de App/,
 *    listo para abrir directamente en Excel.
 */

const FOLDER_ID = '1Y4ES6_FPgMZnnJX2IdqowYd8InkOGE5x';
const SHEET_NAME = 'Registro de Entradas y Salidas';
const SIGNATURES_FOLDER_NAME = 'Firmas';
const HEADERS = [
  'ID',
  'Fecha',
  'Hora',
  'Tipo',
  'Alumno/a',
  'Curso',
  'Familiar',
  'DNI / NIE',
  'Parentesco',
  'Firma (Drive)',
  'Observaciones',
  'Timestamp ISO'
];

function getOrCreateSpreadsheet_() {
  const folder = DriveApp.getFolderById(FOLDER_ID);
  const files = folder.getFilesByName(SHEET_NAME);
  if (files.hasNext()) {
    return SpreadsheetApp.openById(files.next().getId());
  }

  const ss = SpreadsheetApp.create(SHEET_NAME);
  const file = DriveApp.getFileById(ss.getId());
  folder.addFile(file);
  DriveApp.getRootFolder().removeFile(file);

  const sheet = ss.getActiveSheet();
  sheet.setName('Registros');
  sheet.appendRow(HEADERS);
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, HEADERS.length)
    .setFontWeight('bold')
    .setBackground('#f2f2f7');
  sheet.autoResizeColumns(1, HEADERS.length);
  return ss;
}

function getOrCreateSignaturesFolder_() {
  const parent = DriveApp.getFolderById(FOLDER_ID);
  const folders = parent.getFoldersByName(SIGNATURES_FOLDER_NAME);
  if (folders.hasNext()) {
    return folders.next();
  }
  return parent.createFolder(SIGNATURES_FOLDER_NAME);
}

function saveSignatureImage_(rec) {
  if (!rec.signatureDataUrl || rec.signatureDataUrl.indexOf('data:image/png;base64,') !== 0) {
    return '';
  }
  const base64 = rec.signatureDataUrl.replace(/^data:image\/png;base64,/, '');
  const bytes = Utilities.base64Decode(base64);
  const safeStudent = String(rec.student || 'alumno')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-zA-Z0-9]+/g, '-')
    .replace(/^-|-$/g, '')
    .slice(0, 32);
  const safeTime = String(rec.time || '000000').replace(/:/g, '');
  const fileName = 'firma-' + (rec.date || '') + '-' + safeTime + '-' + safeStudent + '.png';
  const blob = Utilities.newBlob(bytes, 'image/png', fileName);
  const sigFolder = getOrCreateSignaturesFolder_();
  const file = sigFolder.createFile(blob);
  return file.getUrl();
}

function getRecords_() {
  const sheet = getOrCreateSpreadsheet_().getSheets()[0];
  const values = sheet.getDataRange().getDisplayValues();
  if (values.length <= 1) return [];

  return values
    .slice(1)
    .filter((row) => row[0] || row[4])
    .map((r) => ({
      id: String(r[0] || ''),
      date: String(r[1] || ''),
      time: String(r[2] || ''),
      type: String(r[3] || '').toLowerCase() === 'salida' ? 'salida' : 'entrada',
      student: String(r[4] || ''),
      course: String(r[5] || ''),
      guardian: String(r[6] || ''),
      dni: String(r[7] || ''),
      relationship: String(r[8] || ''),
      signatureUrl: String(r[9] || ''),
      notes: String(r[10] || ''),
      isoTimestamp: String(r[11] || ''),
      synced: true
    }))
    .reverse();
}

function addRecord_(rec) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getOrCreateSpreadsheet_().getSheets()[0];
    const sigUrl = saveSignatureImage_(rec);
    sheet.appendRow([
      rec.id || Utilities.getUuid().slice(0, 12),
      rec.date || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'),
      rec.time || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'HH:mm:ss'),
      rec.type === 'salida' ? 'Salida' : 'Entrada',
      rec.student || '',
      rec.course || '',
      rec.guardian || '',
      rec.dni || '',
      rec.relationship || '',
      sigUrl,
      rec.notes || '',
      rec.isoTimestamp || new Date().toISOString()
    ]);
    updateMonthlyCsvSnapshot_(sheet);
    return { ok: true, id: rec.id, signatureUrl: sigUrl };
  } finally {
    lock.releaseLock();
  }
}

function deleteRecord_(id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getOrCreateSpreadsheet_().getSheets()[0];
    const values = sheet.getDataRange().getValues();
    for (let i = values.length - 1; i >= 1; i--) {
      if (String(values[i][0]) === String(id)) {
        sheet.deleteRow(i + 1);
        updateMonthlyCsvSnapshot_(sheet);
        return { ok: true };
      }
    }
    return { ok: false, error: 'Registro no encontrado' };
  } finally {
    lock.releaseLock();
  }
}

function updateMonthlyCsvSnapshot_(sheet) {
  const folder = DriveApp.getFolderById(FOLDER_ID);
  const now = new Date();
  const ym = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM');
  const fileName = 'entradas-salidas-' + ym + '.csv';
  const rows = sheet.getDataRange().getDisplayValues();
  const csv = '\uFEFF' + rows
    .map((row) =>
      row.map((val) => '"' + String(val).replace(/"/g, '""') + '"').join(';')
    )
    .join('\r\n');

  const existing = folder.getFilesByName(fileName);
  if (existing.hasNext()) {
    existing.next().setContent(csv);
  } else {
    folder.createFile(fileName, csv, MimeType.CSV);
  }
}

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || '';
  if (action === 'ping') {
    return jsonResponse_({
      ok: true,
      folderId: FOLDER_ID,
      sheet: SHEET_NAME
    });
  }
  if (action === 'list') {
    return jsonResponse_({
      ok: true,
      records: getRecords_()
    });
  }

  try {
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Control de Entradas y Salidas')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (err) {
    return jsonResponse_({
      ok: true,
      message: 'Conector de Google Drive activo',
      records: getRecords_()
    });
  }
}

function doPost(e) {
  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (payload.action === 'add' && payload.record) {
      return jsonResponse_(addRecord_(payload.record));
    }
    if (payload.action === 'delete' && payload.id) {
      return jsonResponse_(deleteRecord_(payload.id));
    }
    return jsonResponse_({ ok: false, error: 'Acción no reconocida' });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err) });
  }
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function apiListRecords() { return getRecords_(); }
function apiAddRecord(record) { return addRecord_(record); }
function apiDeleteRecord(id) { return deleteRecord_(id); }
