/* ==========================================================================
   Aulya Pass — Control de Entradas y Salidas + Sincronización Drive
   © 2026 Rafael Sánchez Guzmán. Todos los derechos reservados.
   ========================================================================== */

(() => {
  'use strict';

  const STORAGE_KEYS = {
    RECORDS: 'ces_records_v1',
    SETTINGS: 'ces_settings_v1',
    THEME: 'ces_theme_v1',
    DEMO_DISMISSED: 'ces_demo_seeded_v1'
  };

  const STAGE_COURSES = {
    infantil: {
      label: 'Educación Infantil',
      courses: ['Infantil 3 años', 'Infantil 4 años', 'Infantil 5 años']
    },
    primaria: {
      label: 'Educación Primaria',
      courses: ['1.º Primaria', '2.º Primaria', '3.º Primaria', '4.º Primaria', '5.º Primaria', '6.º Primaria']
    },
    eso: {
      label: 'Educación Secundaria (ESO)',
      courses: ['1.º ESO', '2.º ESO', '3.º ESO', '4.º ESO']
    },
    bachillerato: {
      label: 'Bachillerato',
      courses: ['1.º Bachillerato', '2.º Bachillerato']
    }
  };

  function extractDriveFolderId(raw) {
    const val = String(raw || '').trim();
    if (!val) return '';
    const folderMatch = val.match(/\/folders\/([a-zA-Z0-9_-]{10,})/);
    if (folderMatch) return folderMatch[1];
    const idParam = val.match(/[?&]id=([a-zA-Z0-9_-]{10,})/);
    if (idParam) return idParam[1];
    if (/^[a-zA-Z0-9_-]{10,}$/.test(val)) return val;
    return '';
  }

  function buildAppsScriptCode() {
    const folderId = state.settings.driveFolderId || 'PEGA_AQUI_EL_ID_DE_TU_CARPETA';
    const school = (state.settings.schoolName && state.settings.schoolName !== 'Control Escolar' ? state.settings.schoolName : 'Aulya Pass').replace(/'/g, "\\'");
    return `// Conector Google Drive - ${school}
const FOLDER_ID = '${folderId}';
const SHEET_NAME = 'Registro de Entradas y Salidas - ${school}';
const SIGNATURES_FOLDER_NAME = 'Firmas';
const HEADERS = [
  'ID', 'Fecha', 'Hora', 'Tipo', 'Alumno/a', 'Curso',
  'Familiar', 'DNI / NIE', 'Parentesco', 'Firma (Drive)', 'Observaciones', 'Timestamp ISO'
];

function getOrCreateSpreadsheet_() {
  const folder = DriveApp.getFolderById(FOLDER_ID);
  const files = folder.getFilesByName(SHEET_NAME);
  if (files.hasNext()) return SpreadsheetApp.openById(files.next().getId());
  const ss = SpreadsheetApp.create(SHEET_NAME);
  const file = DriveApp.getFileById(ss.getId());
  folder.addFile(file);
  DriveApp.getRootFolder().removeFile(file);
  const sheet = ss.getActiveSheet();
  sheet.setName('Registros');
  sheet.appendRow(HEADERS);
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  return ss;
}

function getOrCreateSignaturesFolder_() {
  const parent = DriveApp.getFolderById(FOLDER_ID);
  const folders = parent.getFoldersByName(SIGNATURES_FOLDER_NAME);
  return folders.hasNext() ? folders.next() : parent.createFolder(SIGNATURES_FOLDER_NAME);
}

function saveSignatureImage_(rec) {
  if (!rec.signatureDataUrl || rec.signatureDataUrl.indexOf('data:image/png;base64,') !== 0) return '';
  const base64 = rec.signatureDataUrl.replace(/^data:image\\/png;base64,/, '');
  const bytes = Utilities.base64Decode(base64);
  const safeStudent = String(rec.student || 'alumno').normalize('NFD').replace(/[\\u0300-\\u036f]/g, '').replace(/[^a-zA-Z0-9]+/g, '-').slice(0, 32);
  const fileName = 'firma-' + (rec.date || '') + '-' + String(rec.time || '').replace(/:/g, '') + '-' + safeStudent + '.png';
  const file = getOrCreateSignaturesFolder_().createFile(Utilities.newBlob(bytes, 'image/png', fileName));
  return file.getUrl();
}

function getRecords_() {
  const sheet = getOrCreateSpreadsheet_().getSheets()[0];
  const values = sheet.getDataRange().getDisplayValues();
  if (values.length <= 1) return [];
  return values.slice(1).filter((r) => r[0] || r[4]).map((r) => ({
    id: String(r[0] || ''), date: String(r[1] || ''), time: String(r[2] || ''),
    type: String(r[3] || '').toLowerCase() === 'salida' ? 'salida' : 'entrada',
    student: String(r[4] || ''), course: String(r[5] || ''), guardian: String(r[6] || ''),
    dni: String(r[7] || ''), relationship: String(r[8] || ''), signatureUrl: String(r[9] || ''),
    notes: String(r[10] || ''), isoTimestamp: String(r[11] || ''), synced: true
  })).reverse();
}

function addRecord_(rec) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getOrCreateSpreadsheet_().getSheets()[0];
    const sigUrl = saveSignatureImage_(rec);
    sheet.appendRow([
      rec.id, rec.date, rec.time, rec.type === 'salida' ? 'Salida' : 'Entrada',
      rec.student, rec.course, rec.guardian, rec.dni || '', rec.relationship,
      sigUrl, rec.notes || '', rec.isoTimestamp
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
      if (String(values[i][0]) === String(id)) { sheet.deleteRow(i + 1); updateMonthlyCsvSnapshot_(sheet); return { ok: true }; }
    }
    return { ok: false, error: 'Not found' };
  } finally {
    lock.releaseLock();
  }
}

function updateMonthlyCsvSnapshot_(sheet) {
  const folder = DriveApp.getFolderById(FOLDER_ID);
  const ym = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM');
  const fileName = 'entradas-salidas-' + ym + '.csv';
  const rows = sheet.getDataRange().getDisplayValues();
  const csv = '\\uFEFF' + rows.map((row) => row.map((v) => '"' + String(v).replace(/"/g, '""') + '"').join(';')).join('\\r\\n');
  const existing = folder.getFilesByName(fileName);
  if (existing.hasNext()) existing.next().setContent(csv);
  else folder.createFile(fileName, csv, MimeType.CSV);
}

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || '';
  if (action === 'ping') return jsonResponse_({ ok: true, folderId: FOLDER_ID, sheet: SHEET_NAME });
  if (action === 'list') return jsonResponse_({ ok: true, records: getRecords_() });
  try {
    return HtmlService.createHtmlOutputFromFile('Index').setTitle('Aulya Pass · Entradas y Salidas').addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (err) {
    return jsonResponse_({ ok: true, message: 'Conector activo', records: getRecords_() });
  }
}

function doPost(e) {
  const payload = JSON.parse(e.postData.contents || '{}');
  if (payload.action === 'add' && payload.record) return jsonResponse_(addRecord_(payload.record));
  if (payload.action === 'delete' && payload.id) return jsonResponse_(deleteRecord_(payload.id));
  return jsonResponse_({ ok: false, error: 'Acción no reconocida' });
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function apiListRecords() { return getRecords_(); }
function apiAddRecord(rec) { return addRecord_(rec); }
function apiDeleteRecord(id) { return deleteRecord_(id); }`;
  }

  // ========================================================================
  // State
  // ========================================================================
  const state = {
    activeTab: 'registro',
    movementType: 'entrada',
    group: 'A',
    relationship: 'Madre',
    records: [],
    settings: {
      schoolName: 'Aulya Pass',
      stages: ['infantil', 'primaria'],
      lines: 2,
      driveFolderId: '',
      scriptUrl: '',
      pinEnabled: true,
      privacyMode: true,
      pin: '1234',
      lateAlertEnabled: true,
      lateCutoff: '09:10',
      lateMonthlyLimit: 5
    },
    adminUnlocked: false,
    filters: {
      search: '',
      course: '',
      type: '',
      range: 'today',
      dateFrom: '',
      dateTo: ''
    },
    syncing: false,
    isNativeAppsScript: typeof window.google !== 'undefined' &&
      window.google.script &&
      typeof window.google.script.run !== 'undefined'
  };

  // ========================================================================
  // DOM References
  // ========================================================================
  const $ = (id) => document.getElementById(id);

  const dom = {
    schoolNameDisplay: $('schoolNameDisplay'),
    tabBtnRegistro: $('tabBtnRegistro'),
    tabBtnHistorial: $('tabBtnHistorial'),
    navHistorialLockIcon: $('navHistorialLockIcon'),
    todayCountBadge: $('todayCountBadge'),
    viewRegistro: $('viewRegistro'),
    viewHistorial: $('viewHistorial'),

    btnLockSession: $('btnLockSession'),
    driveStatusDot: $('driveStatusDot'),
    driveStatusLabel: $('driveStatusLabel'),
    btnOpenDriveSettings: $('btnOpenDriveSettings'),
    btnOpenSettings: $('btnOpenSettings'),
    btnToggleTheme: $('btnToggleTheme'),
    themeIconSun: $('themeIconSun'),
    themeIconMoon: $('themeIconMoon'),

    liveDate: $('liveDate'),
    liveTime: $('liveTime'),

    entryForm: $('entryForm'),
    btnTypeEntrada: $('btnTypeEntrada'),
    btnTypeSalida: $('btnTypeSalida'),
    inputStudent: $('inputStudent'),
    studentSuggestions: $('studentSuggestions'),
    errorStudent: $('errorStudent'),
    courseRow: $('courseRow'),
    selectCourse: $('selectCourse'),
    groupSegmented: $('groupSegmented'),
    errorCourse: $('errorCourse'),
    inputGuardian: $('inputGuardian'),
    guardianSuggestions: $('guardianSuggestions'),
    errorGuardian: $('errorGuardian'),
    inputDni: $('inputDni'),
    dniHint: $('dniHint'),
    errorDni: $('errorDni'),
    relationshipGroup: $('relationshipGroup'),
    inputNotes: $('inputNotes'),
    signaturePadWrap: $('signaturePadWrap'),
    signatureCanvas: $('signatureCanvas'),
    btnClearSignature: $('btnClearSignature'),
    errorSignature: $('errorSignature'),
    btnSubmitRecord: $('btnSubmitRecord'),
    submitBtnLabel: $('submitBtnLabel'),

    confirmationView: $('confirmationView'),
    confirmCheckCircle: $('confirmCheckCircle'),
    confirmTitle: $('confirmTitle'),
    confirmSubtitle: $('confirmSubtitle'),
    confirmReceipt: $('confirmReceipt'),
    btnNewEntry: $('btnNewEntry'),
    btnGoToHistoryFromConfirm: $('btnGoToHistoryFromConfirm'),
    autoResetNote: $('autoResetNote'),

    recentTodayCard: $('recentTodayCard'),
    recentTodayTitle: $('recentTodayTitle'),
    recentTodayList: $('recentTodayList'),
    btnSeeAllHistory: $('btnSeeAllHistory'),
    privacyFooter: $('privacyFooter'),

    demoBanner: $('demoBanner'),
    btnClearDemo: $('btnClearDemo'),
    lateSummaryBanner: $('lateSummaryBanner'),
    lateSummaryTitle: $('lateSummaryTitle'),
    lateSummaryChips: $('lateSummaryChips'),
    statTotal: $('statTotal'),
    statEntradas: $('statEntradas'),
    statSalidas: $('statSalidas'),
    statAlumnos: $('statAlumnos'),

    filterSearch: $('filterSearch'),
    btnClearSearch: $('btnClearSearch'),
    filterCourse: $('filterCourse'),
    filterType: $('filterType'),
    filterDateFrom: $('filterDateFrom'),
    filterDateTo: $('filterDateTo'),
    btnSyncDriveNow: $('btnSyncDriveNow'),
    btnSyncLabel: $('btnSyncLabel'),
    btnExportCsv: $('btnExportCsv'),

    recordsTableBody: $('recordsTableBody'),
    mobileRecordsList: $('mobileRecordsList'),
    emptyHistoryState: $('emptyHistoryState'),
    tableContainer: $('tableContainer'),
    btnResetFilters: $('btnResetFilters'),

    settingsModal: $('settingsModal'),
    btnCloseSettings: $('btnCloseSettings'),
    inputSchoolName: $('inputSchoolName'),
    btnSaveSchoolName: $('btnSaveSchoolName'),
    settingsStagesGroup: $('settingsStagesGroup'),
    settingsLinesGroup: $('settingsLinesGroup'),
    btnCopySchoolShareLink: $('btnCopySchoolShareLink'),
    inputDriveFolder: $('inputDriveFolder'),
    btnSaveDriveFolder: $('btnSaveDriveFolder'),
    driveFolderOpenLink: $('driveFolderOpenLink'),
    driveFolderParsedMsg: $('driveFolderParsedMsg'),
    inputScriptUrl: $('inputScriptUrl'),
    btnSaveAndTestDrive: $('btnSaveAndTestDrive'),
    btnSyncPending: $('btnSyncPending'),
    btnDisconnectDrive: $('btnDisconnectDrive'),
    driveConnectionMsg: $('driveConnectionMsg'),
    btnCopyAppsScript: $('btnCopyAppsScript'),
    appsScriptSnippet: $('appsScriptSnippet'),
    togglePinEnabled: $('togglePinEnabled'),
    togglePrivacyMode: $('togglePrivacyMode'),
    inputNewPin: $('inputNewPin'),
    inputConfirmPin: $('inputConfirmPin'),
    btnSavePin: $('btnSavePin'),
    pinChangeMsg: $('pinChangeMsg'),
    toggleLateAlertEnabled: $('toggleLateAlertEnabled'),
    inputLateCutoff: $('inputLateCutoff'),
    inputLateLimit: $('inputLateLimit'),
    btnSettingsExportCsv: $('btnSettingsExportCsv'),
    btnExportJson: $('btnExportJson'),
    btnResetAllData: $('btnResetAllData'),

    signatureModal: $('signatureModal'),
    btnCloseSignatureModal: $('btnCloseSignatureModal'),
    signatureModalImg: $('signatureModalImg'),
    signatureModalDetails: $('signatureModalDetails'),
    btnDownloadSignatureImg: $('btnDownloadSignatureImg'),

    pinModal: $('pinModal'),
    pinModalSubtitle: $('pinModalSubtitle'),
    pinDots: $('pinDots'),
    pinErrorText: $('pinErrorText'),
    pinKeypad: $('pinKeypad'),
    btnCancelPin: $('btnCancelPin'),
    btnBackspacePin: $('btnBackspacePin'),

    lateAlertModal: $('lateAlertModal'),
    lateAlertDesc: $('lateAlertDesc'),
    lateAlertDatesTitle: $('lateAlertDatesTitle'),
    lateAlertDatesGrid: $('lateAlertDatesGrid'),
    btnAckLateAlert: $('btnAckLateAlert'),

    toast: $('toast')
  };

  // ========================================================================
  // Date & Format Helpers
  // ========================================================================
  function toLocalISODate(date) {
    const y = date.getFullYear();
    const m = String(date.getMonth() + 1).padStart(2, '0');
    const d = String(date.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }

  function toLocalTime(date) {
    return date.toLocaleTimeString('es-ES', {
      hour: '2-digit',
      minute: '2-digit',
      second: '2-digit',
      hour12: false
    });
  }

  function formatDisplayDate(isoDate) {
    if (!isoDate) return '';
    const [y, m, d] = isoDate.split('-');
    return `${d}/${m}/${y}`;
  }

  function formatFullSpanishDate(date) {
    const formatted = date.toLocaleDateString('es-ES', {
      weekday: 'long',
      day: 'numeric',
      month: 'long',
      year: 'numeric'
    });
    return formatted.charAt(0).toUpperCase() + formatted.slice(1);
  }

  function escapeHtml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function generateId() {
    if (window.crypto && crypto.randomUUID) {
      return crypto.randomUUID().slice(0, 12);
    }
    return 'reg_' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
  }

  let toastTimer = null;
  function showToast(message) {
    dom.toast.textContent = message;
    dom.toast.classList.add('is-visible');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => {
      dom.toast.classList.remove('is-visible');
    }, 2800);
  }

  // ========================================================================
  // Persistence & Demo Seed
  // ========================================================================
  function loadState() {
    try {
      const savedSettings = JSON.parse(localStorage.getItem(STORAGE_KEYS.SETTINGS) || 'null');
      if (savedSettings) {
        state.settings = { ...state.settings, ...savedSettings };
      }
      const savedRecords = JSON.parse(localStorage.getItem(STORAGE_KEYS.RECORDS) || 'null');
      if (Array.isArray(savedRecords)) {
        state.records = savedRecords;
      } else if (!localStorage.getItem(STORAGE_KEYS.DEMO_DISMISSED)) {
        state.records = createDemoRecords();
        saveRecords();
        localStorage.setItem(STORAGE_KEYS.DEMO_DISMISSED, '1');
      }
    } catch (err) {
      console.warn('Error cargando almacenamiento local:', err);
      state.records = [];
    }

    const savedTheme = localStorage.getItem(STORAGE_KEYS.THEME);
    if (savedTheme === 'dark' || savedTheme === 'light') {
      applyTheme(savedTheme);
    } else if (window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches) {
      applyTheme('dark');
    } else {
      applyTheme('light');
    }
  }

  function createDemoRecords() {
    const now = new Date();
    const today = toLocalISODate(now);
    const yesterdayDate = new Date(now.getTime() - 86400000);
    const yesterday = toLocalISODate(yesterdayDate);

    return [
      {
        id: 'demo-1',
        date: today,
        time: '09:14:22',
        type: 'entrada',
        student: 'Lucía Martínez Gómez',
        course: '3.º Primaria A',
        guardian: 'Carmen Gómez Ruiz',
        dni: '47281934Y',
        relationship: 'Madre',
        notes: 'Cita pediatra a primera hora',
        isoTimestamp: `${today}T09:14:22`,
        synced: false,
        demo: true
      },
      {
        id: 'demo-2',
        date: today,
        time: '11:05:48',
        type: 'salida',
        student: 'Mateo Fernández López',
        course: '5.º Primaria B',
        guardian: 'Javier Fernández Díaz',
        dni: '51904218A',
        relationship: 'Padre',
        notes: 'Consulta odontología',
        isoTimestamp: `${today}T11:05:48`,
        synced: false,
        demo: true
      },
      {
        id: 'demo-3',
        date: today,
        time: '12:32:10',
        type: 'entrada',
        student: 'Sofía Navarro Torres',
        course: 'Infantil 5 años A',
        guardian: 'Elena Torres Morales',
        dni: '23819450Y',
        relationship: 'Abuelo/a',
        notes: '',
        isoTimestamp: `${today}T12:32:10`,
        synced: false,
        demo: true
      },
      {
        id: 'demo-4',
        date: yesterday,
        time: '13:18:05',
        type: 'salida',
        student: 'Hugo Sánchez Vidal',
        course: '6.º Primaria B',
        guardian: 'Laura Vidal Pérez',
        dni: '71452890D',
        relationship: 'Madre',
        notes: 'Salida autorizada',
        isoTimestamp: `${yesterday}T13:18:05`,
        synced: false,
        demo: true
      }
    ];
  }

  function saveRecords() {
    try {
      localStorage.setItem(STORAGE_KEYS.RECORDS, JSON.stringify(state.records));
    } catch (err) {
      console.warn('No se pudo guardar en localStorage:', err);
    }
  }

  function saveSettings() {
    try {
      localStorage.setItem(STORAGE_KEYS.SETTINGS, JSON.stringify(state.settings));
    } catch (err) {
      console.warn('No se pudo guardar configuración:', err);
    }
  }

  function applyTheme(theme) {
    document.documentElement.setAttribute('data-theme', theme);
    localStorage.setItem(STORAGE_KEYS.THEME, theme);
    const isDark = theme === 'dark';
    dom.themeIconSun.style.display = isDark ? 'block' : 'none';
    dom.themeIconMoon.style.display = isDark ? 'none' : 'block';
    dom.themeIconSun.toggleAttribute('hidden', !isDark);
    dom.themeIconMoon.toggleAttribute('hidden', isDark);
    if (typeof redrawSignatureStrokes === 'function') {
      redrawSignatureStrokes();
    }
  }

  // ========================================================================
  // Google Drive Sync Service (Apps Script Native or Webhook URL)
  // ========================================================================
  function isDriveConnected() {
    return state.isNativeAppsScript || Boolean(state.settings.scriptUrl.trim());
  }

  function updateDriveStatusUI() {
    const connected = isDriveConnected();
    const pendingCount = state.records.filter((r) => !r.synced && !r.demo).length;

    dom.driveStatusDot.classList.toggle('is-connected', connected && !state.syncing);
    dom.driveStatusDot.classList.toggle('is-syncing', state.syncing);

    if (state.syncing) {
      dom.driveStatusLabel.textContent = 'Sincronizando…';
    } else if (connected) {
      dom.driveStatusLabel.textContent = pendingCount > 0
        ? `Drive (${pendingCount} pend.)`
        : 'Drive conectado';
    } else {
      dom.driveStatusLabel.textContent = 'Guardado local';
    }

    dom.btnSyncLabel.textContent = connected ? 'Sincronizar Drive' : 'Conectar Drive';
    dom.btnDisconnectDrive.hidden = !state.settings.scriptUrl.trim() || state.isNativeAppsScript;
    dom.btnSyncPending.hidden = !connected || pendingCount === 0;
    if (pendingCount > 0) {
      dom.btnSyncPending.textContent = `Sincronizar pendientes (${pendingCount})`;
    }
  }

  async function pushRecordToDrive(record) {
    if (!isDriveConnected()) return false;
    state.syncing = true;
    updateDriveStatusUI();

    try {
      if (state.isNativeAppsScript) {
        await new Promise((resolve, reject) => {
          window.google.script.run
            .withSuccessHandler(resolve)
            .withFailureHandler(reject)
            .apiAddRecord(record);
        });
      } else {
        const res = await fetch(state.settings.scriptUrl.trim(), {
          method: 'POST',
          headers: { 'Content-Type': 'text/plain;charset=utf-8' },
          body: JSON.stringify({ action: 'add', record })
        });
        if (!res.ok) throw new Error(`HTTP ${res.status}`);
      }
      record.synced = true;
      saveRecords();
      return true;
    } catch (err) {
      console.warn('Error al sincronizar con Drive:', err);
      return false;
    } finally {
      state.syncing = false;
      updateDriveStatusUI();
      renderAll();
    }
  }

  async function deleteRecordFromDrive(id) {
    if (!isDriveConnected()) return;
    try {
      if (state.isNativeAppsScript) {
        await new Promise((resolve, reject) => {
          window.google.script.run
            .withSuccessHandler(resolve)
            .withFailureHandler(reject)
            .apiDeleteRecord(id);
        });
      } else {
        await fetch(state.settings.scriptUrl.trim(), {
          method: 'POST',
          headers: { 'Content-Type': 'text/plain;charset=utf-8' },
          body: JSON.stringify({ action: 'delete', id })
        });
      }
    } catch (err) {
      console.warn('No se pudo eliminar en Drive:', err);
    }
  }

  async function syncWithDrive(showFeedback = true) {
    if (!isDriveConnected()) {
      openSettingsModal();
      return;
    }

    state.syncing = true;
    updateDriveStatusUI();

    try {
      // 1. Subir registros pendientes no-demo
      const pending = state.records.filter((r) => !r.synced && !r.demo);
      for (const rec of pending) {
        if (state.isNativeAppsScript) {
          await new Promise((resolve, reject) => {
            window.google.script.run
              .withSuccessHandler(resolve)
              .withFailureHandler(reject)
              .apiAddRecord(rec);
          });
        } else {
          const res = await fetch(state.settings.scriptUrl.trim(), {
            method: 'POST',
            headers: { 'Content-Type': 'text/plain;charset=utf-8' },
            body: JSON.stringify({ action: 'add', record: rec })
          });
          if (!res.ok) throw new Error(`HTTP ${res.status}`);
        }
        rec.synced = true;
      }

      // 2. Descargar historial compartido desde Drive
      let remoteRecords = [];
      if (state.isNativeAppsScript) {
        remoteRecords = await new Promise((resolve, reject) => {
          window.google.script.run
            .withSuccessHandler(resolve)
            .withFailureHandler(reject)
            .apiListRecords();
        });
      } else {
        const url = new URL(state.settings.scriptUrl.trim());
        url.searchParams.set('action', 'list');
        const res = await fetch(url.toString());
        if (!res.ok) throw new Error(`HTTP ${res.status}`);
        const data = await res.json();
        if (Array.isArray(data.records)) {
          remoteRecords = data.records;
        }
      }

      // Combinar por ID sin duplicar
      const map = new Map();
      remoteRecords.forEach((r) => map.set(r.id, { ...r, synced: true }));
      state.records.forEach((r) => {
        if (!map.has(r.id) && !r.demo) {
          map.set(r.id, r);
        }
      });

      state.records = Array.from(map.values()).sort((a, b) =>
        String(b.isoTimestamp || '').localeCompare(String(a.isoTimestamp || ''))
      );
      saveRecords();

      if (showFeedback) {
        showToast('Sincronizado con Google Drive (App/)');
      }
    } catch (err) {
      console.warn('Error en sincronización:', err);
      if (showFeedback) {
        showToast('No se pudo conectar con Drive. Revisa la URL en Ajustes.');
      }
    } finally {
      state.syncing = false;
      updateDriveStatusUI();
      renderAll();
    }
  }

  // ========================================================================
  // Live Clock
  // ========================================================================
  function updateClock() {
    const now = new Date();
    dom.liveDate.textContent = formatFullSpanishDate(now);
    dom.liveTime.textContent = toLocalTime(now);
  }

  // ========================================================================
  // Autocomplete Helpers (Returning Students & Guardians)
  // ========================================================================
  function getUniqueStudents() {
    const map = new Map();
    for (const r of state.records) {
      const key = r.student.trim().toLowerCase();
      if (key && !map.has(key)) {
        map.set(key, { student: r.student, course: r.course });
      }
    }
    return Array.from(map.values());
  }

  function getSuggestedGuardians(studentName) {
    const map = new Map();
    const target = studentName.trim().toLowerCase();
    // Prioritize guardians associated with the typed student
    const sorted = [...state.records].sort((a, b) => {
      const aMatch = target && a.student.trim().toLowerCase() === target ? 1 : 0;
      const bMatch = target && b.student.trim().toLowerCase() === target ? 1 : 0;
      return bMatch - aMatch;
    });
    for (const r of sorted) {
      const key = r.guardian.trim().toLowerCase();
      if (key && !map.has(key)) {
        map.set(key, {
          guardian: r.guardian,
          dni: r.dni || '',
          relationship: r.relationship
        });
      }
    }
    return Array.from(map.values());
  }

  // ========================================================================
  // DNI / NIE Validation (España)
  // ========================================================================
  const DNI_LETTERS = 'TRWAGMYFPDXBNJZSQVHLCKE';

  function normalizeDni(raw) {
    return String(raw || '').toUpperCase().replace(/[\s-]+/g, '').trim();
  }

  function evaluateDni(raw) {
    const val = normalizeDni(raw);
    if (!val) return { status: 'empty', normalized: '' };

    const dniMatch = val.match(/^(\d{8})([A-Z])$/);
    if (dniMatch) {
      const expected = DNI_LETTERS[parseInt(dniMatch[1], 10) % 23];
      return {
        status: dniMatch[2] === expected ? 'valid' : 'bad-letter',
        normalized: val,
        expected
      };
    }

    const nieMatch = val.match(/^([XYZ])(\d{7})([A-Z])$/);
    if (nieMatch) {
      const prefixMap = { X: '0', Y: '1', Z: '2' };
      const num = parseInt(prefixMap[nieMatch[1]] + nieMatch[2], 10);
      const expected = DNI_LETTERS[num % 23];
      return {
        status: nieMatch[3] === expected ? 'valid' : 'bad-letter',
        normalized: val,
        expected
      };
    }

    // Otros documentos oficiales (ej. Pasaporte extranjero)
    if (val.length >= 6 && /^[A-Z0-9]+$/.test(val)) {
      return { status: 'other', normalized: val };
    }
    return { status: 'incomplete', normalized: val };
  }

  function updateDniHintUI() {
    const res = evaluateDni(dom.inputDni.value);
    dom.dniHint.classList.remove('is-valid', 'is-warn');
    if (res.status === 'valid') {
      dom.dniHint.textContent = 'Válido';
      dom.dniHint.classList.add('is-valid');
    } else if (res.status === 'bad-letter') {
      dom.dniHint.textContent = 'Revisa la letra';
      dom.dniHint.classList.add('is-warn');
    } else {
      dom.dniHint.textContent = '';
    }
  }

  // ========================================================================
  // Touch Signature Pad (Pointer Events · Retina HiDPI · Tablet Ready)
  // ========================================================================
  const signatureState = {
    strokes: [], // Array of strokes; each stroke is [{ x: 0..1, y: 0..1 }]
    currentStroke: null,
    drawing: false,
    activePointerId: null,
    ctx: null,
    cssWidth: 1,
    cssHeight: 1
  };

  function getSignatureInkColor() {
    return document.documentElement.getAttribute('data-theme') === 'dark'
      ? '#f5f5f7'
      : '#1d1d1f';
  }

  function drawStrokeOnCtx(ctx, stroke, width, height, inkColor, baseLineWidth) {
    if (!stroke || stroke.length === 0) return;
    ctx.strokeStyle = inkColor;
    ctx.fillStyle = inkColor;
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';
    ctx.lineWidth = baseLineWidth;

    if (stroke.length === 1) {
      const p = stroke[0];
      ctx.beginPath();
      ctx.arc(p.x * width, p.y * height, baseLineWidth * 0.55, 0, Math.PI * 2);
      ctx.fill();
      return;
    }

    ctx.beginPath();
    ctx.moveTo(stroke[0].x * width, stroke[0].y * height);
    for (let i = 1; i < stroke.length - 1; i++) {
      const currX = stroke[i].x * width;
      const currY = stroke[i].y * height;
      const nextX = stroke[i + 1].x * width;
      const nextY = stroke[i + 1].y * height;
      const midX = (currX + nextX) / 2;
      const midY = (currY + nextY) / 2;
      ctx.quadraticCurveTo(currX, currY, midX, midY);
    }
    const last = stroke[stroke.length - 1];
    ctx.lineTo(last.x * width, last.y * height);
    ctx.stroke();
  }

  function redrawSignatureStrokes() {
    const ctx = signatureState.ctx;
    if (!ctx) return;
    const { cssWidth, cssHeight } = signatureState;
    ctx.clearRect(0, 0, cssWidth, cssHeight);
    const ink = getSignatureInkColor();
    for (const stroke of signatureState.strokes) {
      drawStrokeOnCtx(ctx, stroke, cssWidth, cssHeight, ink, 2.5);
    }
  }

  function resizeSignatureCanvas() {
    const canvas = dom.signatureCanvas;
    if (!canvas) return;
    const rect = canvas.getBoundingClientRect();
    if (rect.width < 10 || rect.height < 10) return;

    const dpr = Math.min(window.devicePixelRatio || 1, 3);
    signatureState.cssWidth = rect.width;
    signatureState.cssHeight = rect.height;
    canvas.width = Math.round(rect.width * dpr);
    canvas.height = Math.round(rect.height * dpr);

    const ctx = canvas.getContext('2d');
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    signatureState.ctx = ctx;
    redrawSignatureStrokes();
  }

  function hasSignature() {
    return signatureState.strokes.length > 0;
  }

  function updateSignatureUI() {
    const signed = hasSignature();
    dom.signaturePadWrap.classList.toggle('has-signature', signed);
    dom.btnClearSignature.hidden = !signed;
    if (signed) {
      dom.signaturePadWrap.classList.remove('is-invalid');
      dom.errorSignature.hidden = true;
    }
  }

  function clearSignature() {
    signatureState.strokes = [];
    signatureState.currentStroke = null;
    signatureState.drawing = false;
    redrawSignatureStrokes();
    updateSignatureUI();
  }

  function exportSignatureDataUrl() {
    if (!hasSignature()) return '';
    const exportW = 600;
    const exportH = 220;
    const offscreen = document.createElement('canvas');
    offscreen.width = exportW;
    offscreen.height = exportH;
    const ctx = offscreen.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, exportW, exportH);
    for (const stroke of signatureState.strokes) {
      drawStrokeOnCtx(ctx, stroke, exportW, exportH, '#1d1d1f', 3.0);
    }
    return offscreen.toDataURL('image/png');
  }

  function initSignaturePad() {
    const canvas = dom.signatureCanvas;
    if (!canvas) return;

    resizeSignatureCanvas();
    if (typeof ResizeObserver !== 'undefined') {
      const ro = new ResizeObserver(() => resizeSignatureCanvas());
      ro.observe(dom.signaturePadWrap);
    }
    window.addEventListener('resize', resizeSignatureCanvas);

    const getNormalizedPoint = (e) => {
      const rect = canvas.getBoundingClientRect();
      const x = Math.max(0, Math.min(1, (e.clientX - rect.left) / rect.width));
      const y = Math.max(0, Math.min(1, (e.clientY - rect.top) / rect.height));
      return { x, y };
    };

    canvas.addEventListener('pointerdown', (e) => {
      if (e.button && e.button !== 0) return;
      e.preventDefault();
      if (signatureState.cssWidth < 10) resizeSignatureCanvas();
      canvas.setPointerCapture(e.pointerId);
      signatureState.drawing = true;
      signatureState.activePointerId = e.pointerId;
      signatureState.currentStroke = [getNormalizedPoint(e)];
      signatureState.strokes.push(signatureState.currentStroke);
      dom.signaturePadWrap.classList.add('is-drawing');
      updateSignatureUI();
      redrawSignatureStrokes();
    });

    canvas.addEventListener('pointermove', (e) => {
      if (!signatureState.drawing || e.pointerId !== signatureState.activePointerId) return;
      e.preventDefault();
      const pt = getNormalizedPoint(e);
      const last = signatureState.currentStroke[signatureState.currentStroke.length - 1];
      const dx = (pt.x - last.x) * signatureState.cssWidth;
      const dy = (pt.y - last.y) * signatureState.cssHeight;
      if (dx * dx + dy * dy < 1.5) return;
      signatureState.currentStroke.push(pt);
      redrawSignatureStrokes();
    });

    const endStroke = (e) => {
      if (!signatureState.drawing || e.pointerId !== signatureState.activePointerId) return;
      signatureState.drawing = false;
      signatureState.activePointerId = null;
      signatureState.currentStroke = null;
      dom.signaturePadWrap.classList.remove('is-drawing');
    };

    canvas.addEventListener('pointerup', endStroke);
    canvas.addEventListener('pointercancel', endStroke);
    dom.btnClearSignature.addEventListener('click', clearSignature);
  }

  function parseCourseAndGroup(fullCourse) {
    const trimmed = (fullCourse || '').trim();
    const match = trimmed.match(/^(.*)\s+([A-D])$/);
    if (match) {
      return { course: match[1], group: match[2] };
    }
    return { course: trimmed, group: 'A' };
  }

  function renderStudentSuggestions() {
    if (isPrivacyActive()) {
      dom.studentSuggestions.hidden = true;
      return;
    }
    const query = dom.inputStudent.value.trim().toLowerCase();
    if (query.length < 2) {
      dom.studentSuggestions.hidden = true;
      return;
    }
    const matches = getUniqueStudents()
      .filter((item) => item.student.toLowerCase().includes(query))
      .slice(0, 5);

    if (matches.length === 0) {
      dom.studentSuggestions.hidden = true;
      return;
    }

    dom.studentSuggestions.innerHTML = matches
      .map(
        (m, idx) => `
        <button type="button" class="autocomplete-item" data-idx="${idx}">
          <span>${escapeHtml(m.student)}</span>
          <span class="autocomplete-sub">${escapeHtml(m.course)}</span>
        </button>`
      )
      .join('');
    dom.studentSuggestions.hidden = false;

    dom.studentSuggestions.querySelectorAll('.autocomplete-item').forEach((btn, idx) => {
      btn.addEventListener('mousedown', (e) => {
        e.preventDefault();
        const chosen = matches[idx];
        dom.inputStudent.value = chosen.student;
        const parsed = parseCourseAndGroup(chosen.course);
        const courseExists = Array.from(dom.selectCourse.options).some(
          (opt) => opt.value === parsed.course
        );
        if (courseExists) {
          dom.selectCourse.value = parsed.course;
          selectGroup(parsed.group);
        }
        dom.studentSuggestions.hidden = true;
        dom.inputStudent.classList.remove('is-invalid');
        dom.errorStudent.hidden = true;
        dom.selectCourse.classList.remove('is-invalid');
        dom.errorCourse.hidden = true;
        dom.inputGuardian.focus();
      });
    });
  }

  function renderGuardianSuggestions() {
    if (isPrivacyActive()) {
      dom.guardianSuggestions.hidden = true;
      return;
    }
    const query = dom.inputGuardian.value.trim().toLowerCase();
    if (query.length < 2) {
      dom.guardianSuggestions.hidden = true;
      return;
    }
    const matches = getSuggestedGuardians(dom.inputStudent.value)
      .filter((item) => item.guardian.toLowerCase().includes(query))
      .slice(0, 5);

    if (matches.length === 0) {
      dom.guardianSuggestions.hidden = true;
      return;
    }

    dom.guardianSuggestions.innerHTML = matches
      .map(
        (m, idx) => `
        <button type="button" class="autocomplete-item" data-idx="${idx}">
          <span>${escapeHtml(m.guardian)}</span>
          <span class="autocomplete-sub">${escapeHtml(m.dni ? `${m.dni} · ${m.relationship}` : m.relationship)}</span>
        </button>`
      )
      .join('');
    dom.guardianSuggestions.hidden = false;

    dom.guardianSuggestions.querySelectorAll('.autocomplete-item').forEach((btn, idx) => {
      btn.addEventListener('mousedown', (e) => {
        e.preventDefault();
        const chosen = matches[idx];
        dom.inputGuardian.value = chosen.guardian;
        if (chosen.dni) {
          dom.inputDni.value = chosen.dni;
          dom.inputDni.classList.remove('is-invalid');
          dom.errorDni.hidden = true;
          updateDniHintUI();
        }
        selectRelationship(chosen.relationship);
        dom.guardianSuggestions.hidden = true;
        dom.inputGuardian.classList.remove('is-invalid');
        dom.errorGuardian.hidden = true;
      });
    });
  }

  // ========================================================================
  // Movement Type & Relationship Controls
  // ========================================================================
  function setMovementType(type) {
    state.movementType = type;
    const isEntrada = type === 'entrada';

    dom.btnTypeEntrada.classList.toggle('is-selected', isEntrada);
    dom.btnTypeEntrada.setAttribute('aria-pressed', String(isEntrada));
    dom.btnTypeSalida.classList.toggle('is-selected', !isEntrada);
    dom.btnTypeSalida.setAttribute('aria-pressed', String(!isEntrada));

    dom.btnSubmitRecord.classList.toggle('is-entrada', isEntrada);
    dom.btnSubmitRecord.classList.toggle('is-salida', !isEntrada);
    dom.submitBtnLabel.textContent = isEntrada ? 'Registrar Entrada' : 'Registrar Salida';
  }

  const ALL_GROUPS = ['A', 'B', 'C', 'D'];

  function getActiveGroups() {
    const count = Math.max(1, Math.min(4, Number(state.settings.lines) || 2));
    return count === 1 ? [] : ALL_GROUPS.slice(0, count);
  }

  function renderCourseAndGroupControls() {
    const enabledStages = Array.isArray(state.settings.stages) && state.settings.stages.length > 0
      ? state.settings.stages
      : ['infantil', 'primaria'];
    const prevCourse = dom.selectCourse.value;

    const optgroupsHtml = ['infantil', 'primaria', 'eso', 'bachillerato']
      .filter((key) => enabledStages.includes(key))
      .map((key) => {
        const cfg = STAGE_COURSES[key];
        const opts = cfg.courses
          .map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`)
          .join('');
        return `<optgroup label="${escapeHtml(cfg.label)}">${opts}</optgroup>`;
      })
      .join('');

    dom.selectCourse.innerHTML = `<option value="">Curso…</option>${optgroupsHtml}`;
    if (Array.from(dom.selectCourse.options).some((o) => o.value === prevCourse)) {
      dom.selectCourse.value = prevCourse;
    }

    const groups = getActiveGroups();
    if (groups.length === 0) {
      dom.courseRow.classList.add('is-single-line');
      dom.groupSegmented.hidden = true;
      state.group = '';
    } else {
      dom.courseRow.classList.remove('is-single-line');
      dom.groupSegmented.hidden = false;
      if (!groups.includes(state.group)) state.group = groups[0];
      dom.groupSegmented.innerHTML = groups
        .map(
          (g) => `<button type="button" class="group-seg-btn${g === state.group ? ' is-selected' : ''}" data-group="${g}" aria-pressed="${g === state.group}">${g}</button>`
        )
        .join('');
      dom.groupSegmented.querySelectorAll('.group-seg-btn').forEach((btn) => {
        btn.addEventListener('click', () => selectGroup(btn.dataset.group));
      });
    }
  }

  function selectGroup(value) {
    const groups = getActiveGroups();
    if (groups.length === 0) {
      state.group = '';
      return;
    }
    state.group = groups.includes(value) ? value : groups[0];
    dom.groupSegmented.querySelectorAll('.group-seg-btn').forEach((btn) => {
      const active = btn.dataset.group === state.group;
      btn.classList.toggle('is-selected', active);
      btn.setAttribute('aria-pressed', String(active));
    });
  }

  function selectRelationship(value) {
    state.relationship = value;
    dom.relationshipGroup.querySelectorAll('.choice-pill').forEach((btn) => {
      btn.classList.toggle('is-selected', btn.dataset.value === value);
    });
  }

  // ========================================================================
  // Submit New Record
  // ========================================================================
  async function handleFormSubmit(e) {
    e.preventDefault();

    const student = dom.inputStudent.value.trim();
    const courseBase = dom.selectCourse.value.trim();
    const group = getActiveGroups().length > 0 ? state.group : '';
    const guardian = dom.inputGuardian.value.trim();
    const dniEval = evaluateDni(dom.inputDni.value);
    const notes = dom.inputNotes.value.trim();

    let valid = true;

    if (!student) {
      dom.inputStudent.classList.add('is-invalid');
      dom.errorStudent.hidden = false;
      valid = false;
    } else {
      dom.inputStudent.classList.remove('is-invalid');
      dom.errorStudent.hidden = true;
    }

    if (!courseBase) {
      dom.selectCourse.classList.add('is-invalid');
      dom.errorCourse.hidden = false;
      valid = false;
    } else {
      dom.selectCourse.classList.remove('is-invalid');
      dom.errorCourse.hidden = true;
    }

    if (!guardian) {
      dom.inputGuardian.classList.add('is-invalid');
      dom.errorGuardian.hidden = false;
      valid = false;
    } else {
      dom.inputGuardian.classList.remove('is-invalid');
      dom.errorGuardian.hidden = true;
    }

    if (dniEval.status === 'empty' || dniEval.status === 'incomplete') {
      dom.inputDni.classList.add('is-invalid');
      dom.errorDni.textContent = 'Introduce un DNI / NIE válido (ej. 12345678A).';
      dom.errorDni.hidden = false;
      valid = false;
    } else if (dniEval.status === 'bad-letter') {
      dom.inputDni.classList.add('is-invalid');
      dom.errorDni.textContent = 'La letra del DNI / NIE no coincide. Revísala por favor.';
      dom.errorDni.hidden = false;
      valid = false;
    } else {
      dom.inputDni.classList.remove('is-invalid');
      dom.errorDni.hidden = true;
    }

    if (!hasSignature()) {
      dom.signaturePadWrap.classList.add('is-invalid');
      dom.errorSignature.hidden = false;
      valid = false;
    } else {
      dom.signaturePadWrap.classList.remove('is-invalid');
      dom.errorSignature.hidden = true;
    }

    if (!valid) {
      const firstInvalid = dom.entryForm.querySelector('.is-invalid');
      if (firstInvalid && typeof firstInvalid.focus === 'function') firstInvalid.focus();
      return;
    }

    const now = new Date();
    const courseFull = group ? `${courseBase} ${group}` : courseBase;
    const signatureDataUrl = exportSignatureDataUrl();

    const record = {
      id: generateId(),
      date: toLocalISODate(now),
      time: toLocalTime(now),
      type: state.movementType,
      student,
      course: courseFull,
      guardian,
      dni: dniEval.normalized,
      relationship: state.relationship,
      signatureDataUrl,
      notes,
      isoTimestamp: now.toISOString(),
      synced: false
    };

    state.records.unshift(record);
    saveRecords();
    const lateWarning = evaluateLateAlertForRecord(record);
    showConfirmation(record, lateWarning);
    renderAll();

    if (lateWarning) {
      openLateAlertModal(record, lateWarning);
    }

    // Sincronizar en segundo plano si Google Drive está configurado
    if (isDriveConnected()) {
      const ok = await pushRecordToDrive(record);
      const syncEl = document.getElementById('receiptSyncStatus');
      if (syncEl) {
        syncEl.textContent = ok
          ? 'Guardado en Google Drive'
          : 'Guardado en local (pendiente de Drive)';
      }
    }
  }

  // ========================================================================
  // Control de Retrasos Mensuales (> 09:10 y > 5 al mes)
  // ========================================================================
  function normalizeStudentKey(name) {
    return String(name || '')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toLowerCase()
      .replace(/\s+/g, ' ')
      .trim();
  }

  function getLateCutoff() {
    const val = String(state.settings.lateCutoff || '09:10').trim();
    return /^\d{2}:\d{2}$/.test(val) ? val : '09:10';
  }

  function getLateMonthlyLimit() {
    const n = parseInt(state.settings.lateMonthlyLimit, 10);
    return Number.isFinite(n) && n >= 1 ? n : 5;
  }

  function isLateEntry(record) {
    if (!record || record.type !== 'entrada') return false;
    const hhmm = String(record.time || '').slice(0, 5);
    return /^\d{2}:\d{2}$/.test(hhmm) && hhmm > getLateCutoff();
  }

  function getMonthlyLateEntriesForStudent(studentName, yearMonth) {
    const key = normalizeStudentKey(studentName);
    if (!key || !yearMonth) return [];
    return state.records
      .filter(
        (r) =>
          String(r.date || '').slice(0, 7) === yearMonth &&
          normalizeStudentKey(r.student) === key &&
          isLateEntry(r)
      )
      .sort((a, b) => `${a.date} ${a.time}`.localeCompare(`${b.date} ${b.time}`));
  }

  function evaluateLateAlertForRecord(record) {
    if (state.settings.lateAlertEnabled === false) return null;
    if (!isLateEntry(record)) return null;
    const yearMonth = String(record.date || '').slice(0, 7);
    const entries = getMonthlyLateEntriesForStudent(record.student, yearMonth);
    const limit = getLateMonthlyLimit();
    if (entries.length > limit) {
      return {
        count: entries.length,
        limit,
        cutoff: getLateCutoff(),
        entries
      };
    }
    return null;
  }

  function openLateAlertModal(record, lateInfo) {
    clearReceiptAutoReset();
    dom.lateAlertDesc.innerHTML =
      `<strong>${escapeHtml(record.student)}</strong> (${escapeHtml(record.course)}) acumula ` +
      `<strong>${lateInfo.count} entradas después de las ${escapeHtml(lateInfo.cutoff)}</strong> este mes ` +
      `(el límite es de ${lateInfo.limit} al mes).`;
    dom.lateAlertDatesTitle.textContent = `Entradas después de las ${lateInfo.cutoff} este mes (${lateInfo.count})`;
    dom.lateAlertDatesGrid.innerHTML = lateInfo.entries
      .map(
        (e) => `<span class="late-date-pill">${escapeHtml(formatDisplayDate(e.date))} · ${escapeHtml(e.time.slice(0, 5))}</span>`
      )
      .join('');
    dom.lateAlertModal.hidden = false;
  }

  function closeLateAlertModal() {
    dom.lateAlertModal.hidden = true;
    if (!dom.confirmationView.hidden) {
      startReceiptAutoReset();
    }
  }

  function showConfirmation(record, lateWarning = null) {
    const isEntrada = record.type === 'entrada';
    dom.entryForm.hidden = true;
    dom.confirmationView.hidden = false;

    dom.confirmCheckCircle.classList.toggle('is-entrada', isEntrada);
    dom.confirmCheckCircle.classList.toggle('is-salida', !isEntrada);
    dom.confirmTitle.textContent = isEntrada ? 'Entrada registrada' : 'Salida registrada';
    dom.confirmSubtitle.textContent = `${formatDisplayDate(record.date)} a las ${record.time}`;

    const syncText = isDriveConnected()
      ? 'Sincronizando con Google Drive…'
      : 'Guardado en el dispositivo';

    const rows = [
      ['Alumno/a', record.student],
      ['Curso', record.course],
      ['Familiar', `${record.guardian} (${record.relationship})`],
      ['DNI / NIE', record.dni || '—'],
      ['Movimiento', isEntrada ? 'Entrada al centro' : 'Salida del centro'],
      ['Fecha y hora', `${formatDisplayDate(record.date)} · ${record.time}`],
      ...(record.notes ? [['Observaciones', record.notes]] : []),
      ['Almacenamiento', `<span id="receiptSyncStatus">${syncText}</span>`]
    ];

    const lateBannerHtml = lateWarning
      ? `<div class="receipt-late-banner">
          <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" style="flex-shrink:0;margin-top:1px;">
            <path d="m21.73 18-8-14a2 2 0 0 0-3.48 0l-8 14A2 2 0 0 0 4 21h16a2 2 0 0 0 1.73-3Z"/>
            <path d="M12 9v4"/><path d="M12 17h.01"/>
          </svg>
          <span>Aviso: este alumno/a suma <strong>${lateWarning.count} entradas después de las ${escapeHtml(lateWarning.cutoff)}</strong> este mes (límite: ${lateWarning.limit}).</span>
        </div>`
      : '';

    const sigHtml = record.signatureDataUrl
      ? `<div class="receipt-signature-box"><img src="${record.signatureDataUrl}" alt="Firma registrada" /></div>`
      : '';

    dom.confirmReceipt.innerHTML =
      lateBannerHtml +
      rows
        .map(
          ([k, v]) => `
        <div class="receipt-row">
          <span class="receipt-key">${escapeHtml(k)}</span>
          <span class="receipt-val">${k === 'Almacenamiento' ? v : escapeHtml(v)}</span>
        </div>`
        )
        .join('') +
      sigHtml;

    if (!lateWarning) {
      startReceiptAutoReset();
    }
  }

  let autoResetInterval = null;
  function clearReceiptAutoReset() {
    if (autoResetInterval) {
      clearInterval(autoResetInterval);
      autoResetInterval = null;
    }
    dom.autoResetNote.hidden = true;
    dom.autoResetNote.textContent = '';
  }

  function startReceiptAutoReset() {
    clearReceiptAutoReset();
    if (!isLocked()) return;
    let remaining = 8;
    dom.autoResetNote.hidden = false;
    dom.autoResetNote.textContent = `Volviendo al formulario en ${remaining} s…`;
    autoResetInterval = setInterval(() => {
      remaining -= 1;
      if (remaining <= 0) {
        clearReceiptAutoReset();
        if (!dom.confirmationView.hidden) {
          resetFormForNewEntry();
        }
      } else {
        dom.autoResetNote.textContent = `Volviendo al formulario en ${remaining} s…`;
      }
    }, 1000);
  }

  function resetFormForNewEntry() {
    clearReceiptAutoReset();
    dom.entryForm.reset();
    dom.dniHint.textContent = '';
    dom.dniHint.classList.remove('is-valid', 'is-warn');
    selectGroup('A');
    selectRelationship('Madre');
    clearSignature();
    dom.confirmationView.hidden = true;
    dom.entryForm.hidden = false;
    setTimeout(resizeSignatureCanvas, 30);
    dom.inputStudent.focus();
  }

  // ========================================================================
  // Filtering & History Rendering
  // ========================================================================
  function applyDatePreset(range) {
    state.filters.range = range;
    const now = new Date();
    const today = toLocalISODate(now);

    if (range === 'today') {
      state.filters.dateFrom = today;
      state.filters.dateTo = today;
    } else if (range === 'yesterday') {
      const y = toLocalISODate(new Date(now.getTime() - 86400000));
      state.filters.dateFrom = y;
      state.filters.dateTo = y;
    } else if (range === 'week') {
      const w = toLocalISODate(new Date(now.getTime() - 6 * 86400000));
      state.filters.dateFrom = w;
      state.filters.dateTo = today;
    } else if (range === 'month') {
      const firstOfMonth = toLocalISODate(new Date(now.getFullYear(), now.getMonth(), 1));
      state.filters.dateFrom = firstOfMonth;
      state.filters.dateTo = today;
    } else {
      state.filters.dateFrom = '';
      state.filters.dateTo = '';
    }

    dom.filterDateFrom.value = state.filters.dateFrom;
    dom.filterDateTo.value = state.filters.dateTo;

    document.querySelectorAll('.preset-chip').forEach((chip) => {
      chip.classList.toggle('is-active', chip.dataset.range === range);
    });

    renderHistory();
  }

  function getFilteredRecords() {
    const q = normalizeStudentKey(state.filters.search);
    const { course, type, dateFrom, dateTo } = state.filters;

    return state.records.filter((r) => {
      if (type && r.type !== type) return false;
      if (course && r.course !== course) return false;
      if (dateFrom && r.date < dateFrom) return false;
      if (dateTo && r.date > dateTo) return false;
      if (q) {
        const haystack = normalizeStudentKey(`${r.student} ${r.course} ${r.guardian} ${r.dni || ''} ${r.relationship} ${r.notes || ''}`);
        if (!haystack.includes(q)) return false;
      }
      return true;
    });
  }

  function renderCourseFilterOptions() {
    const courses = Array.from(new Set(state.records.map((r) => r.course).filter(Boolean))).sort();
    const current = state.filters.course;
    dom.filterCourse.innerHTML =
      '<option value="">Todos los cursos</option>' +
      courses.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join('');
    dom.filterCourse.value = courses.includes(current) ? current : '';
  }

  function renderRecentToday() {
    const today = toLocalISODate(new Date());
    const todayRecords = state.records.filter((r) => r.date === today);
    dom.todayCountBadge.textContent = String(todayRecords.length);

    if (todayRecords.length === 0) {
      dom.recentTodayTitle.textContent = 'Hoy todavía no hay movimientos';
      dom.recentTodayList.innerHTML =
        '<div style="font-size: 13.5px; color: var(--text-tertiary); padding: 6px 0;">Los registros que realices aparecerán aquí al instante.</div>';
      return;
    }

    dom.recentTodayTitle.textContent = `Últimos movimientos de hoy (${todayRecords.length})`;
    const slice = todayRecords.slice(0, 4);

    dom.recentTodayList.innerHTML = slice
      .map((r) => {
        const isEntrada = r.type === 'entrada';
        const dniPart = r.dni ? ` · ${r.dni}` : '';
        return `
        <div class="recent-item">
          <div class="recent-left">
            <span class="badge ${isEntrada ? 'badge-entrada' : 'badge-salida'}">
              ${isEntrada ? 'Entrada' : 'Salida'}
            </span>
            <div class="recent-main">
              <div class="recent-student">${escapeHtml(r.student)}</div>
              <div class="recent-detail">${escapeHtml(r.guardian)} (${escapeHtml(r.relationship)})${escapeHtml(dniPart)}</div>
            </div>
          </div>
          <div class="recent-right">
            <div class="recent-time">${escapeHtml(r.time.slice(0, 5))}</div>
            <div class="recent-course">${escapeHtml(r.course)}</div>
          </div>
        </div>`;
      })
      .join('');
  }

  function openSignatureModal(record) {
    if (!record || !record.signatureDataUrl) return;
    const isEntrada = record.type === 'entrada';
    dom.signatureModalImg.src = record.signatureDataUrl;
    dom.btnDownloadSignatureImg.href = record.signatureDataUrl;
    const safeName = record.student.toLowerCase().replace(/[^a-z0-9]+/gi, '-').replace(/^-|-$/g, '');
    dom.btnDownloadSignatureImg.download = `firma-${record.date}-${safeName || 'registro'}.png`;

    const details = [
      ['Alumno/a', `${record.student} (${record.course})`],
      ['Familiar', `${record.guardian} · ${record.relationship}`],
      ['DNI / NIE', record.dni || '—'],
      ['Movimiento', `${isEntrada ? 'Entrada' : 'Salida'} · ${formatDisplayDate(record.date)} ${record.time}`]
    ];
    dom.signatureModalDetails.innerHTML = details
      .map(
        ([k, v]) => `
        <div class="receipt-row">
          <span class="receipt-key">${escapeHtml(k)}</span>
          <span class="receipt-val">${escapeHtml(v)}</span>
        </div>`
      )
      .join('');
    dom.signatureModal.hidden = false;
  }

  function closeSignatureModal() {
    dom.signatureModal.hidden = true;
  }

  function renderMonthlyLateSummary() {
    if (state.settings.lateAlertEnabled === false) {
      dom.lateSummaryBanner.hidden = true;
      return;
    }
    const currentYM = toLocalISODate(new Date()).slice(0, 7);
    const limit = getLateMonthlyLimit();
    const cutoff = getLateCutoff();
    const counts = new Map();

    for (const r of state.records) {
      if (String(r.date || '').slice(0, 7) !== currentYM || !isLateEntry(r)) continue;
      const key = normalizeStudentKey(r.student);
      if (!key) continue;
      const prev = counts.get(key) || { student: r.student, course: r.course, count: 0 };
      prev.count += 1;
      counts.set(key, prev);
    }

    const flagged = Array.from(counts.values())
      .filter((item) => item.count > limit)
      .sort((a, b) => b.count - a.count);

    if (flagged.length === 0) {
      dom.lateSummaryBanner.hidden = true;
      return;
    }

    dom.lateSummaryBanner.hidden = false;
    dom.lateSummaryTitle.textContent =
      `Aviso de retrasos este mes (más de ${limit} entradas después de las ${cutoff})`;
    dom.lateSummaryChips.innerHTML = flagged
      .map(
        (item) => `
        <button type="button" class="late-student-chip" data-filter-student="${escapeHtml(item.student)}" title="Filtrar registros de este alumno/a">
          <span>${escapeHtml(item.student)}</span>
          <span style="color: var(--text-secondary); font-size: 11.5px;">${escapeHtml(item.course)}</span>
          <span class="late-chip-count">${item.count}</span>
        </button>`
      )
      .join('');

    dom.lateSummaryChips.querySelectorAll('[data-filter-student]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const name = btn.dataset.filterStudent;
        state.filters.search = name;
        dom.filterSearch.value = name;
        dom.btnClearSearch.hidden = false;
        state.filters.type = 'entrada';
        dom.filterType.value = 'entrada';
        applyDatePreset('month');
      });
    });
  }

  function renderHistory() {
    const hasDemo = state.records.some((r) => r.demo);
    dom.demoBanner.hidden = !hasDemo;
    renderMonthlyLateSummary();

    const filtered = getFilteredRecords();
    const entradas = filtered.filter((r) => r.type === 'entrada').length;
    const salidas = filtered.filter((r) => r.type === 'salida').length;
    const uniqueStudents = new Set(filtered.map((r) => r.student.trim().toLowerCase())).size;

    dom.statTotal.textContent = String(filtered.length);
    dom.statEntradas.textContent = String(entradas);
    dom.statSalidas.textContent = String(salidas);
    dom.statAlumnos.textContent = String(uniqueStudents);

    if (filtered.length === 0) {
      dom.recordsTableBody.innerHTML = '';
      dom.mobileRecordsList.innerHTML = '';
      dom.emptyHistoryState.hidden = false;
      dom.tableContainer.style.display = 'none';
      return;
    }

    dom.emptyHistoryState.hidden = true;
    dom.tableContainer.style.display = '';

    // Desktop table rows
    dom.recordsTableBody.innerHTML = filtered
      .map((r) => {
        const isEntrada = r.type === 'entrada';
        const lateTag = isLateEntry(r)
          ? `<span class="badge-late" title="Entrada posterior a las ${escapeHtml(getLateCutoff())}">Retraso</span>`
          : '';
        const syncHtml = r.synced
          ? `<span class="sync-icon is-synced" title="Sincronizado en Google Drive">
              <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M20 6 9 17l-5-5"/></svg>
              Drive
            </span>`
          : `<span class="sync-icon" title="Guardado en este dispositivo">Local</span>`;

        let sigCellHtml = '<span style="color: var(--text-tertiary); font-size: 12.5px;">—</span>';
        if (r.signatureDataUrl) {
          sigCellHtml = `
            <button type="button" class="sig-thumb-btn" data-view-sig="${escapeHtml(r.id)}" title="Ver firma en tamaño completo">
              <img class="sig-mini-preview" src="${r.signatureDataUrl}" alt="Firma" />
              <span>Ver</span>
            </button>`;
        } else if (r.signatureUrl) {
          sigCellHtml = `<a class="drive-folder-link" href="${escapeHtml(r.signatureUrl)}" target="_blank" rel="noopener noreferrer" style="font-size: 12.5px;">Drive ↗</a>`;
        }

        return `
        <tr>
          <td class="cell-datetime">
            <div class="cell-time">${escapeHtml(r.time)}</div>
            <div class="cell-date">${escapeHtml(formatDisplayDate(r.date))}</div>
          </td>
          <td>
            <span class="badge ${isEntrada ? 'badge-entrada' : 'badge-salida'}">
              ${isEntrada ? 'Entrada' : 'Salida'}
            </span>${lateTag}
          </td>
          <td class="cell-primary">${escapeHtml(r.student)}</td>
          <td><span class="badge badge-course">${escapeHtml(r.course)}</span></td>
          <td>${escapeHtml(r.guardian)}</td>
          <td class="cell-dni">${escapeHtml(r.dni || '—')}</td>
          <td>${escapeHtml(r.relationship)}</td>
          <td>${sigCellHtml}</td>
          <td><div class="cell-note" title="${escapeHtml(r.notes || '')}">${escapeHtml(r.notes || '—')}</div></td>
          <td>${syncHtml}</td>
          <td>
            <button type="button" class="row-delete-btn" data-delete-id="${escapeHtml(r.id)}" title="Eliminar registro" aria-label="Eliminar registro">
              <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round">
                <polyline points="3 6 5 6 21 6"/>
                <path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/>
                <path d="M10 11v6M14 11v6"/>
              </svg>
            </button>
          </td>
        </tr>`;
      })
      .join('');

    // Mobile stacked cards
    dom.mobileRecordsList.innerHTML = filtered
      .map((r) => {
        const isEntrada = r.type === 'entrada';
        const lateTag = isLateEntry(r) ? '<span class="badge-late">Retraso</span>' : '';
        const sigBtn = r.signatureDataUrl
          ? `<button type="button" class="sig-thumb-btn" data-view-sig="${escapeHtml(r.id)}" style="margin-top: 4px; width: fit-content;">
              <img class="sig-mini-preview" src="${r.signatureDataUrl}" alt="Firma" />
              <span>Ver firma</span>
            </button>`
          : '';
        return `
        <div class="mobile-record-card">
          <div class="mobile-record-top">
            <div>
              <span class="badge ${isEntrada ? 'badge-entrada' : 'badge-salida'}">
                ${isEntrada ? 'Entrada' : 'Salida'}
              </span>${lateTag}
            </div>
            <span style="font-size: 13px; font-weight: 600; font-variant-numeric: tabular-nums;">
              ${escapeHtml(formatDisplayDate(r.date))} · ${escapeHtml(r.time.slice(0, 5))}
            </span>
          </div>
          <div class="cell-primary">${escapeHtml(r.student)} <span style="font-weight: 400; color: var(--text-secondary);">(${escapeHtml(r.course)})</span></div>
          <div class="mobile-record-meta">
            <span>${escapeHtml(r.guardian)} · ${escapeHtml(r.relationship)}</span>
            ${r.dni ? `<span>· DNI: ${escapeHtml(r.dni)}</span>` : ''}
            ${r.notes ? `<span>· ${escapeHtml(r.notes)}</span>` : ''}
          </div>
          ${sigBtn}
        </div>`;
      })
      .join('');

    // Attach signature viewer listeners
    document.querySelectorAll('[data-view-sig]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const rec = state.records.find((r) => r.id === btn.dataset.viewSig);
        if (rec) openSignatureModal(rec);
      });
    });

    // Attach delete listeners
    dom.recordsTableBody.querySelectorAll('[data-delete-id]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const id = btn.dataset.deleteId;
        const rec = state.records.find((r) => r.id === id);
        if (!rec) return;
        if (!confirm(`¿Eliminar el registro de ${rec.student} (${rec.time})?`)) return;
        state.records = state.records.filter((r) => r.id !== id);
        saveRecords();
        deleteRecordFromDrive(id);
        renderAll();
        showToast('Registro eliminado');
      });
    });
  }

  function renderAll() {
    const displayName = (!state.settings.schoolName || state.settings.schoolName === 'Control Escolar') ? 'Aulya Pass' : state.settings.schoolName;
    dom.schoolNameDisplay.textContent = displayName;
    const brandSub = document.getElementById('brandSubtitle');
    if (brandSub) brandSub.textContent = displayName === 'Aulya Pass' ? 'Entradas y salidas' : 'Aulya Pass · Entradas y salidas';
    renderCourseFilterOptions();
    renderRecentToday();
    renderHistory();
    updateDriveStatusUI();
    updateSecurityUI();
  }

  // ========================================================================
  // PIN Security & Tablet Kiosk Privacy (RGPD)
  // ========================================================================
  const pinState = {
    buffer: '',
    pendingAction: null,
    shaking: false
  };

  function isLocked() {
    return Boolean(state.settings.pinEnabled && !state.adminUnlocked);
  }

  function isPrivacyActive() {
    return Boolean(isLocked() && state.settings.privacyMode);
  }

  function updateSecurityUI() {
    const locked = isLocked();
    const privateMode = isPrivacyActive();

    dom.navHistorialLockIcon.hidden = !locked;
    dom.todayCountBadge.hidden = locked;
    dom.btnLockSession.hidden = !(state.settings.pinEnabled && state.adminUnlocked);
    dom.recentTodayCard.hidden = privateMode;
    dom.privacyFooter.hidden = !locked;
    dom.btnGoToHistoryFromConfirm.hidden = locked;
  }

  function lockAdminSession(silent = false) {
    state.adminUnlocked = false;
    closeSettingsModal();
    closeSignatureModal();
    if (state.activeTab !== 'registro') {
      applyTabView('registro');
    }
    updateSecurityUI();
    if (!silent) {
      showToast('Panel bloqueado · Modo recepción activo');
    }
  }

  function updatePinDotsUI() {
    const dots = dom.pinDots.querySelectorAll('.pin-dot');
    dots.forEach((dot, idx) => {
      dot.classList.toggle('is-filled', idx < pinState.buffer.length);
    });
  }

  function openPinModal(subtitle, onSuccess) {
    pinState.buffer = '';
    pinState.pendingAction = onSuccess;
    pinState.shaking = false;
    dom.pinModalSubtitle.textContent = subtitle || 'Introduce el PIN de 4 dígitos para continuar';
    dom.pinErrorText.textContent = '';
    dom.pinDots.classList.remove('is-shaking');
    updatePinDotsUI();
    dom.pinModal.hidden = false;
  }

  function closePinModal() {
    dom.pinModal.hidden = true;
    pinState.buffer = '';
    pinState.pendingAction = null;
  }

  function requirePinThen(actionFn, subtitle) {
    if (!isLocked()) {
      actionFn();
      return;
    }
    openPinModal(subtitle, actionFn);
  }

  function pushPinDigit(digit) {
    if (dom.pinModal.hidden || pinState.shaking || pinState.buffer.length >= 4) return;
    pinState.buffer += digit;
    dom.pinErrorText.textContent = '';
    updatePinDotsUI();

    if (pinState.buffer.length === 4) {
      const expected = String(state.settings.pin || '1234');
      if (pinState.buffer === expected) {
        const action = pinState.pendingAction;
        state.adminUnlocked = true;
        closePinModal();
        updateSecurityUI();
        if (typeof action === 'function') action();
      } else {
        pinState.shaking = true;
        dom.pinErrorText.textContent = 'PIN incorrecto. Inténtalo de nuevo.';
        dom.pinDots.classList.remove('is-shaking');
        void dom.pinDots.offsetWidth;
        dom.pinDots.classList.add('is-shaking');
        setTimeout(() => {
          pinState.buffer = '';
          pinState.shaking = false;
          dom.pinDots.classList.remove('is-shaking');
          updatePinDotsUI();
        }, 420);
      }
    }
  }

  function popPinDigit() {
    if (dom.pinModal.hidden || pinState.shaking || pinState.buffer.length === 0) return;
    pinState.buffer = pinState.buffer.slice(0, -1);
    dom.pinErrorText.textContent = '';
    updatePinDotsUI();
  }

  function saveNewPin() {
    const next = dom.inputNewPin.value.trim();
    const confirmVal = dom.inputConfirmPin.value.trim();
    if (!/^\d{4}$/.test(next)) {
      dom.pinChangeMsg.textContent = 'El PIN debe tener exactamente 4 dígitos numéricos.';
      dom.pinChangeMsg.style.color = 'var(--accent-red-text)';
      return;
    }
    if (next !== confirmVal) {
      dom.pinChangeMsg.textContent = 'Los dos códigos PIN no coinciden.';
      dom.pinChangeMsg.style.color = 'var(--accent-red-text)';
      return;
    }
    state.settings.pin = next;
    saveSettings();
    dom.inputNewPin.value = '';
    dom.inputConfirmPin.value = '';
    dom.pinChangeMsg.textContent = 'PIN actualizado correctamente.';
    dom.pinChangeMsg.style.color = 'var(--accent-green-text)';
    showToast('Nuevo PIN de 4 dígitos guardado');
  }

  // ========================================================================
  // Export CSV (Spanish Excel Ready: UTF-8 BOM + Semicolon Delimiter)
  // ========================================================================
  function exportToCsv(useFiltered = true) {
    const list = useFiltered ? getFilteredRecords() : state.records;
    if (list.length === 0) {
      showToast('No hay registros para exportar');
      return;
    }

    const headers = [
      'Fecha',
      'Hora',
      'Movimiento',
      'Retraso',
      'Alumno/a',
      'Curso',
      'Familiar',
      'DNI / NIE',
      'Parentesco',
      'Firma',
      'Observaciones',
      'Estado Drive'
    ];

    const escapeCsv = (val) => `"${String(val ?? '').replace(/"/g, '""')}"`;

    const lines = [
      headers.map(escapeCsv).join(';'),
      ...list.map((r) =>
        [
          formatDisplayDate(r.date),
          r.time,
          r.type === 'salida' ? 'Salida' : 'Entrada',
          isLateEntry(r) ? 'Sí' : 'No',
          r.student,
          r.course,
          r.guardian,
          r.dni || '',
          r.relationship,
          r.signatureUrl || (r.signatureDataUrl ? 'Firmado' : 'Sin firma'),
          r.notes || '',
          r.synced ? 'Google Drive' : 'Local'
        ]
          .map(escapeCsv)
          .join(';')
      )
    ];

    const blob = new Blob(['\uFEFF' + lines.join('\r\n')], {
      type: 'text/csv;charset=utf-8;'
    });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `entradas-salidas-${toLocalISODate(new Date())}.csv`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
    showToast(`Exportados ${list.length} registros a CSV`);
  }

  function exportToJson() {
    const blob = new Blob([JSON.stringify(state.records, null, 2)], {
      type: 'application/json;charset=utf-8;'
    });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `respaldo-entradas-salidas-${toLocalISODate(new Date())}.json`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
    showToast('Respaldo JSON descargado');
  }

  // ========================================================================
  // Navigation & Settings Modal
  // ========================================================================
  function applyTabView(tab) {
    state.activeTab = tab;
    const isReg = tab === 'registro';

    dom.tabBtnRegistro.classList.toggle('is-active', isReg);
    dom.tabBtnRegistro.setAttribute('aria-selected', String(isReg));
    dom.tabBtnHistorial.classList.toggle('is-active', !isReg);
    dom.tabBtnHistorial.setAttribute('aria-selected', String(!isReg));

    dom.viewRegistro.hidden = !isReg;
    dom.viewHistorial.hidden = isReg;

    if (isReg) {
      setTimeout(resizeSignatureCanvas, 30);
    } else {
      renderHistory();
    }
  }

  function switchTab(tab) {
    if (tab === 'historial') {
      requirePinThen(() => applyTabView('historial'), 'Introduce el PIN para ver el historial del centro');
      return;
    }
    // Al volver a Registro, bloquear automáticamente para dejar la tablet lista para familias
    if (state.settings.pinEnabled && state.adminUnlocked) {
      state.adminUnlocked = false;
      updateSecurityUI();
    }
    applyTabView('registro');
  }

  function refreshSettingsDriveSnippetUI() {
    const id = state.settings.driveFolderId || '';
    dom.appsScriptSnippet.textContent = buildAppsScriptCode();
    if (id) {
      dom.driveFolderOpenLink.href = `https://drive.google.com/drive/folders/${encodeURIComponent(id)}`;
      dom.driveFolderOpenLink.hidden = false;
      dom.driveFolderParsedMsg.textContent = `ID de carpeta configurado: ${id}`;
      dom.driveFolderParsedMsg.style.color = 'var(--accent-green-text)';
    } else {
      dom.driveFolderOpenLink.hidden = true;
      dom.driveFolderParsedMsg.textContent = 'Sin carpeta configurada todavía. Pega el enlace de Drive de este colegio.';
      dom.driveFolderParsedMsg.style.color = 'var(--text-tertiary)';
    }
  }

  function syncSettingsSchoolControlsUI() {
    const stages = Array.isArray(state.settings.stages) && state.settings.stages.length > 0
      ? state.settings.stages
      : ['infantil', 'primaria'];
    dom.settingsStagesGroup.querySelectorAll('[data-stage]').forEach((btn) => {
      btn.classList.toggle('is-selected', stages.includes(btn.dataset.stage));
    });
    const lines = String(state.settings.lines || 2);
    dom.settingsLinesGroup.querySelectorAll('[data-lines]').forEach((btn) => {
      btn.classList.toggle('is-selected', btn.dataset.lines === lines);
    });
  }

  function encodeSchoolConfig(cfg) {
    const json = JSON.stringify(cfg);
    const bytes = new TextEncoder().encode(json);
    let bin = '';
    bytes.forEach((b) => { bin += String.fromCharCode(b); });
    return btoa(bin).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
  }

  function decodeSchoolConfig(b64) {
    const padded = b64.replace(/-/g, '+').replace(/_/g, '/') + '==='.slice((b64.length + 3) % 4);
    const bin = atob(padded);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    return JSON.parse(new TextDecoder().decode(bytes));
  }

  function applyConfigFromUrlHash() {
    const hash = window.location.hash || '';
    if (!hash.startsWith('#config=')) return false;
    try {
      const payload = decodeSchoolConfig(hash.slice('#config='.length));
      if (!payload || typeof payload !== 'object') return false;
      if (typeof payload.schoolName === 'string' && payload.schoolName.trim()) {
        state.settings.schoolName = payload.schoolName.trim();
      }
      if (Array.isArray(payload.stages) && payload.stages.length > 0) {
        const validStages = payload.stages.filter((s) => STAGE_COURSES[s]);
        if (validStages.length > 0) state.settings.stages = validStages;
      }
      if ([1, 2, 3, 4].includes(Number(payload.lines))) {
        state.settings.lines = Number(payload.lines);
      }
      if (typeof payload.driveFolderId === 'string') {
        state.settings.driveFolderId = extractDriveFolderId(payload.driveFolderId);
      }
      if (typeof payload.scriptUrl === 'string') {
        state.settings.scriptUrl = payload.scriptUrl.trim();
      }
      if (typeof payload.lateAlertEnabled === 'boolean') {
        state.settings.lateAlertEnabled = payload.lateAlertEnabled;
      }
      if (typeof payload.lateCutoff === 'string' && /^\d{2}:\d{2}$/.test(payload.lateCutoff)) {
        state.settings.lateCutoff = payload.lateCutoff;
      }
      if (Number.isFinite(Number(payload.lateMonthlyLimit)) && Number(payload.lateMonthlyLimit) >= 1) {
        state.settings.lateMonthlyLimit = Number(payload.lateMonthlyLimit);
      }
      saveSettings();
      if (window.history && window.history.replaceState) {
        window.history.replaceState(null, '', window.location.pathname + window.location.search);
      }
      showToast(`Configuración de ${state.settings.schoolName} aplicada`);
      return true;
    } catch (err) {
      console.warn('No se pudo importar configuración de la URL:', err);
      return false;
    }
  }

  function openSettingsModal() {
    requirePinThen(() => {
      dom.inputSchoolName.value = (!state.settings.schoolName || state.settings.schoolName === 'Control Escolar') ? 'Aulya Pass' : state.settings.schoolName;
      dom.inputDriveFolder.value = state.settings.driveFolderId || '';
      dom.inputScriptUrl.value = state.settings.scriptUrl || '';
      dom.togglePinEnabled.checked = Boolean(state.settings.pinEnabled);
      dom.togglePrivacyMode.checked = Boolean(state.settings.privacyMode);
      dom.toggleLateAlertEnabled.checked = state.settings.lateAlertEnabled !== false;
      dom.inputLateCutoff.value = getLateCutoff();
      dom.inputLateLimit.value = String(getLateMonthlyLimit());
      dom.inputNewPin.value = '';
      dom.inputConfirmPin.value = '';
      dom.pinChangeMsg.textContent = '';
      syncSettingsSchoolControlsUI();
      refreshSettingsDriveSnippetUI();
      dom.driveConnectionMsg.textContent = isDriveConnected()
        ? 'Conexión activa con Google Drive de este colegio.'
        : 'Actualmente los registros se guardan en el dispositivo. Conecta Google Apps Script para guardarlos automáticamente en la carpeta de Drive de este colegio.';
      updateDriveStatusUI();
      dom.settingsModal.hidden = false;
    }, 'Introduce el PIN para abrir los ajustes');
  }

  function closeSettingsModal() {
    dom.settingsModal.hidden = true;
  }

  async function saveAndTestDriveConnection() {
    const rawUrl = dom.inputScriptUrl.value.trim();
    if (!rawUrl) {
      dom.driveConnectionMsg.textContent = 'Introduce la URL de implementación de Google Apps Script (/exec).';
      return;
    }

    dom.driveConnectionMsg.textContent = 'Comprobando conexión con Google Drive…';
    try {
      const testUrl = new URL(rawUrl);
      testUrl.searchParams.set('action', 'ping');
      const res = await fetch(testUrl.toString());
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const data = await res.json();
      if (!data.ok) throw new Error('Respuesta no válida');

      state.settings.scriptUrl = rawUrl;
      saveSettings();
      dom.driveConnectionMsg.textContent = 'Conectado correctamente con Google Drive. Sincronizando…';
      await syncWithDrive(true);
      dom.driveConnectionMsg.textContent = 'Conexión verificada y sincronizada con la carpeta de Drive del colegio.';
    } catch (err) {
      dom.driveConnectionMsg.textContent =
        'No se pudo verificar la URL. Asegúrate de desplegar la aplicación web con acceso "Cualquier usuario" y copiar la URL terminada en /exec.';
    }
  }

  // ========================================================================
  // Event Binding
  // ========================================================================
  function bindEvents() {
    // Tabs
    dom.tabBtnRegistro.addEventListener('click', () => switchTab('registro'));
    dom.tabBtnHistorial.addEventListener('click', () => switchTab('historial'));
    dom.btnSeeAllHistory.addEventListener('click', () => switchTab('historial'));
    dom.btnGoToHistoryFromConfirm.addEventListener('click', () => {
      resetFormForNewEntry();
      switchTab('historial');
    });
    dom.btnLockSession.addEventListener('click', () => lockAdminSession(false));

    // Theme
    dom.btnToggleTheme.addEventListener('click', () => {
      const current = document.documentElement.getAttribute('data-theme');
      applyTheme(current === 'dark' ? 'light' : 'dark');
    });

    // Movement selector
    dom.btnTypeEntrada.addEventListener('click', () => setMovementType('entrada'));
    dom.btnTypeSalida.addEventListener('click', () => setMovementType('salida'));

    // Relationship pills
    dom.relationshipGroup.querySelectorAll('.choice-pill').forEach((btn) => {
      btn.addEventListener('click', () => selectRelationship(btn.dataset.value));
    });

    // Autocomplete
    dom.inputStudent.addEventListener('input', () => {
      dom.inputStudent.classList.remove('is-invalid');
      dom.errorStudent.hidden = true;
      renderStudentSuggestions();
    });
    dom.inputStudent.addEventListener('blur', () => {
      setTimeout(() => { dom.studentSuggestions.hidden = true; }, 140);
    });

    dom.selectCourse.addEventListener('change', () => {
      dom.selectCourse.classList.remove('is-invalid');
      dom.errorCourse.hidden = true;
    });

    dom.inputGuardian.addEventListener('input', () => {
      dom.inputGuardian.classList.remove('is-invalid');
      dom.errorGuardian.hidden = true;
      renderGuardianSuggestions();
    });
    dom.inputGuardian.addEventListener('blur', () => {
      setTimeout(() => { dom.guardianSuggestions.hidden = true; }, 140);
    });

    dom.inputDni.addEventListener('input', () => {
      dom.inputDni.classList.remove('is-invalid');
      dom.errorDni.hidden = true;
      updateDniHintUI();
    });

    // Form submit & new entry
    dom.entryForm.addEventListener('submit', handleFormSubmit);
    dom.btnNewEntry.addEventListener('click', resetFormForNewEntry);

    // History filters
    dom.filterSearch.addEventListener('input', () => {
      state.filters.search = dom.filterSearch.value;
      dom.btnClearSearch.hidden = !state.filters.search;
      renderHistory();
    });
    dom.btnClearSearch.addEventListener('click', () => {
      dom.filterSearch.value = '';
      state.filters.search = '';
      dom.btnClearSearch.hidden = true;
      renderHistory();
    });

    dom.filterCourse.addEventListener('change', () => {
      state.filters.course = dom.filterCourse.value;
      renderHistory();
    });

    dom.filterType.addEventListener('change', () => {
      state.filters.type = dom.filterType.value;
      renderHistory();
    });

    document.querySelectorAll('.preset-chip').forEach((chip) => {
      chip.addEventListener('click', () => applyDatePreset(chip.dataset.range));
    });

    const onCustomDateChange = () => {
      state.filters.range = 'custom';
      state.filters.dateFrom = dom.filterDateFrom.value;
      state.filters.dateTo = dom.filterDateTo.value;
      document.querySelectorAll('.preset-chip').forEach((c) => c.classList.remove('is-active'));
      renderHistory();
    };
    dom.filterDateFrom.addEventListener('change', onCustomDateChange);
    dom.filterDateTo.addEventListener('change', onCustomDateChange);

    dom.btnResetFilters.addEventListener('click', () => {
      state.filters.search = '';
      state.filters.course = '';
      state.filters.type = '';
      dom.filterSearch.value = '';
      dom.btnClearSearch.hidden = true;
      dom.filterCourse.value = '';
      dom.filterType.value = '';
      applyDatePreset('all');
    });

    dom.btnClearDemo.addEventListener('click', () => {
      state.records = state.records.filter((r) => !r.demo);
      saveRecords();
      renderAll();
      showToast('Datos de ejemplo eliminados');
    });

    // Export & Sync
    dom.btnExportCsv.addEventListener('click', () => exportToCsv(true));
    dom.btnSettingsExportCsv.addEventListener('click', () => exportToCsv(false));
    dom.btnExportJson.addEventListener('click', exportToJson);
    dom.btnSyncDriveNow.addEventListener('click', () => syncWithDrive(true));

    // Signature Quick Look modal
    dom.btnCloseSignatureModal.addEventListener('click', closeSignatureModal);
    dom.signatureModal.addEventListener('click', (e) => {
      if (e.target === dom.signatureModal) closeSignatureModal();
    });

    // PIN Keypad Modal
    dom.pinKeypad.querySelectorAll('[data-digit]').forEach((btn) => {
      btn.addEventListener('click', () => pushPinDigit(btn.dataset.digit));
    });
    dom.btnBackspacePin.addEventListener('click', popPinDigit);
    dom.btnCancelPin.addEventListener('click', closePinModal);
    dom.pinModal.addEventListener('click', (e) => {
      if (e.target === dom.pinModal) closePinModal();
    });

    // Multi-school stages & lines selectors
    dom.settingsStagesGroup.querySelectorAll('[data-stage]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const stage = btn.dataset.stage;
        const current = new Set(state.settings.stages || ['infantil', 'primaria']);
        if (current.has(stage)) {
          if (current.size <= 1) {
            showToast('Debe haber al menos una etapa activa');
            return;
          }
          current.delete(stage);
        } else {
          current.add(stage);
        }
        state.settings.stages = Array.from(current);
        saveSettings();
        syncSettingsSchoolControlsUI();
        renderCourseAndGroupControls();
        showToast('Etapas del colegio actualizadas');
      });
    });

    dom.settingsLinesGroup.querySelectorAll('[data-lines]').forEach((btn) => {
      btn.addEventListener('click', () => {
        state.settings.lines = Number(btn.dataset.lines) || 2;
        saveSettings();
        syncSettingsSchoolControlsUI();
        renderCourseAndGroupControls();
        showToast(`Configurado para Línea ${state.settings.lines}`);
      });
    });

    dom.btnCopySchoolShareLink.addEventListener('click', async () => {
      const cfg = {
        schoolName: state.settings.schoolName,
        stages: state.settings.stages,
        lines: state.settings.lines,
        driveFolderId: state.settings.driveFolderId,
        scriptUrl: state.settings.scriptUrl,
        lateAlertEnabled: state.settings.lateAlertEnabled !== false,
        lateCutoff: getLateCutoff(),
        lateMonthlyLimit: getLateMonthlyLimit()
      };
      const baseUrl = window.location.href.split('#')[0];
      const shareUrl = `${baseUrl}#config=${encodeSchoolConfig(cfg)}`;
      try {
        await navigator.clipboard.writeText(shareUrl);
        showToast('Enlace de configuración copiado para otras tablets');
      } catch {
        prompt('Copia este enlace para configurar otra tablet del colegio:', shareUrl);
      }
    });

    dom.btnSaveDriveFolder.addEventListener('click', () => {
      const raw = dom.inputDriveFolder.value.trim();
      if (!raw) {
        state.settings.driveFolderId = '';
        saveSettings();
        refreshSettingsDriveSnippetUI();
        showToast('Carpeta de Drive eliminada');
        return;
      }
      const extracted = extractDriveFolderId(raw);
      if (!extracted) {
        dom.driveFolderParsedMsg.textContent = 'No se reconoce un enlace o ID de carpeta de Google Drive válido.';
        dom.driveFolderParsedMsg.style.color = 'var(--accent-red-text)';
        return;
      }
      state.settings.driveFolderId = extracted;
      dom.inputDriveFolder.value = extracted;
      saveSettings();
      refreshSettingsDriveSnippetUI();
      showToast('Carpeta de Drive guardada · Code.gs actualizado');
    });

    // Settings Security Toggles & PIN Change
    dom.togglePinEnabled.addEventListener('change', () => {
      state.settings.pinEnabled = dom.togglePinEnabled.checked;
      saveSettings();
      updateSecurityUI();
      showToast(state.settings.pinEnabled ? 'Protección con PIN activada' : 'Protección con PIN desactivada');
    });
    dom.togglePrivacyMode.addEventListener('change', () => {
      state.settings.privacyMode = dom.togglePrivacyMode.checked;
      saveSettings();
      updateSecurityUI();
      showToast(state.settings.privacyMode ? 'Modo privacidad activado' : 'Modo privacidad desactivado');
    });
    dom.btnSavePin.addEventListener('click', saveNewPin);

    // Late Arrival Settings & Alert Modal
    dom.toggleLateAlertEnabled.addEventListener('change', () => {
      state.settings.lateAlertEnabled = dom.toggleLateAlertEnabled.checked;
      saveSettings();
      renderHistory();
      showToast(state.settings.lateAlertEnabled ? 'Aviso de retrasos activado' : 'Aviso de retrasos desactivado');
    });
    dom.inputLateCutoff.addEventListener('change', () => {
      const val = dom.inputLateCutoff.value.trim();
      if (/^\d{2}:\d{2}$/.test(val)) {
        state.settings.lateCutoff = val;
        saveSettings();
        renderHistory();
        showToast(`Hora límite de entrada actualizada a ${val}`);
      }
    });
    dom.inputLateLimit.addEventListener('change', () => {
      const num = Math.max(1, Math.min(31, parseInt(dom.inputLateLimit.value, 10) || 5));
      state.settings.lateMonthlyLimit = num;
      dom.inputLateLimit.value = String(num);
      saveSettings();
      renderHistory();
      showToast(`Aviso activado al superar ${num} retrasos/mes`);
    });
    dom.btnAckLateAlert.addEventListener('click', closeLateAlertModal);
    dom.lateAlertModal.addEventListener('click', (e) => {
      if (e.target === dom.lateAlertModal) closeLateAlertModal();
    });

    // Settings modal
    dom.btnOpenDriveSettings.addEventListener('click', openSettingsModal);
    dom.btnOpenSettings.addEventListener('click', openSettingsModal);
    dom.btnCloseSettings.addEventListener('click', closeSettingsModal);
    dom.settingsModal.addEventListener('click', (e) => {
      if (e.target === dom.settingsModal) closeSettingsModal();
    });

    // Legal authorship modal
    const legalModal = document.getElementById('legalModal');
    const btnOpenLegal = document.getElementById('btnOpenLegal');
    const btnCloseLegal = document.getElementById('btnCloseLegal');
    const openLegalModal = () => { if (legalModal) legalModal.hidden = false; };
    const closeLegalModal = () => { if (legalModal) legalModal.hidden = true; };
    if (btnOpenLegal) btnOpenLegal.addEventListener('click', openLegalModal);
    if (btnCloseLegal) btnCloseLegal.addEventListener('click', closeLegalModal);
    if (legalModal) {
      legalModal.addEventListener('click', (e) => {
        if (e.target === legalModal) closeLegalModal();
      });
    }

    document.addEventListener('keydown', (e) => {
      if (!dom.pinModal.hidden) {
        if (/^\d$/.test(e.key)) {
          e.preventDefault();
          pushPinDigit(e.key);
        } else if (e.key === 'Backspace') {
          e.preventDefault();
          popPinDigit();
        } else if (e.key === 'Escape') {
          closePinModal();
        }
        return;
      }
      if (e.key === 'Escape') {
        if (!dom.lateAlertModal.hidden) closeLateAlertModal();
        else if (legalModal && !legalModal.hidden) closeLegalModal();
        else if (!dom.signatureModal.hidden) closeSignatureModal();
        else if (!dom.settingsModal.hidden) closeSettingsModal();
      }
    });

    dom.btnSaveSchoolName.addEventListener('click', () => {
      const name = dom.inputSchoolName.value.trim() || 'Aulya Pass';
      state.settings.schoolName = name;
      saveSettings();
      refreshSettingsDriveSnippetUI();
      renderAll();
      showToast('Nombre del centro actualizado');
    });

    dom.btnSaveAndTestDrive.addEventListener('click', saveAndTestDriveConnection);
    dom.btnSyncPending.addEventListener('click', () => syncWithDrive(true));
    dom.btnDisconnectDrive.addEventListener('click', () => {
      state.settings.scriptUrl = '';
      dom.inputScriptUrl.value = '';
      saveSettings();
      updateDriveStatusUI();
      dom.driveConnectionMsg.textContent = 'Desconectado de Google Drive. Guardado en modo local.';
      showToast('Google Drive desconectado');
    });

    dom.btnCopyAppsScript.addEventListener('click', async () => {
      try {
        await navigator.clipboard.writeText(buildAppsScriptCode());
        showToast('Código Code.gs copiado al portapapeles');
      } catch {
        showToast('Selecciona y copia el código manualmente');
      }
    });

    dom.btnResetAllData.addEventListener('click', () => {
      if (!confirm('¿Seguro que deseas vaciar todo el historial guardado en este dispositivo?')) return;
      state.records = [];
      saveRecords();
      renderAll();
      showToast('Historial local vaciado');
    });
  }

  // ========================================================================
  // Init
  // ========================================================================
  function init() {
    loadState();
    applyConfigFromUrlHash();
    renderCourseAndGroupControls();
    bindEvents();
    initSignaturePad();
    updateClock();
    setInterval(updateClock, 1000);
    applyDatePreset('today');
    renderAll();

    if (isDriveConnected()) {
      syncWithDrive(false);
    }
  }

  init();
})();
