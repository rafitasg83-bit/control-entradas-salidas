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

  function generateDriveSecret() {
    if (window.crypto && window.crypto.getRandomValues) {
      const bytes = new Uint8Array(16);
      window.crypto.getRandomValues(bytes);
      return 'AP-' + Array.from(bytes, (b) => b.toString(16).padStart(2, '0')).join('');
    }
    return 'AP-' + Math.random().toString(16).slice(2) + Math.random().toString(16).slice(2);
  }

  function ensureDriveSecret() {
    const current = String(state.settings.driveSecret || '').trim();
    if (current.length >= 16) return current;
    const fresh = generateDriveSecret();
    state.settings.driveSecret = fresh;
    saveSettings();
    if (dom.inputDriveSecret) dom.inputDriveSecret.value = fresh;
    return fresh;
  }

  function buildAppsScriptCode() {
    const school = (state.settings.schoolName && state.settings.schoolName !== 'Control Escolar' ? state.settings.schoolName : 'Aulya Pass').replace(/'/g, "\\'");
    const secret = String(state.settings.driveSecret || '').trim() || 'PEGA_AQUI_LA_CLAVE_SECRETA_DE_AJUSTES';
    const safeSecret = secret.replace(/\\/g, '\\\\').replace(/'/g, "\\'");
    return `// Conector Google Drive protegido (RGPD) - ${school}
const FOLDER_ID = 'PEGA_AQUI_EL_ID_DE_TU_CARPETA';
const API_SECRET = '${safeSecret}';
const SHEET_NAME = 'Registro de Entradas y Salidas - ${school}';
const SIGNATURES_FOLDER_NAME = 'Firmas';
const HEADERS = [
  'ID', 'Fecha', 'Hora', 'Tipo', 'Alumno/a', 'Curso',
  'Familiar', 'DNI / NIE', 'Parentesco', 'Firma (Drive)', 'Observaciones', 'Timestamp ISO'
];

function isAuthorized_(provided) {
  if (!API_SECRET || API_SECRET.indexOf('PEGA_AQUI') === 0 || API_SECRET.length < 16) return false;
  const a = String(provided || '');
  const b = String(API_SECRET);
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < b.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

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

// RGPD: doGet nunca devuelve registros ni IDs de carpeta.
function doGet(e) {
  try {
    return HtmlService.createHtmlOutputFromFile('Index').setTitle('Aulya Pass · Entradas y Salidas').addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (err) {
    return jsonResponse_({ ok: true, secured: true, message: 'Aulya Pass · Conector Drive protegido' });
  }
}

function doPost(e) {
  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!isAuthorized_(payload.secret)) {
      return jsonResponse_({ ok: false, code: 401, error: 'Acceso no autorizado: clave secreta inválida' });
    }
    if (payload.action === 'ping') return jsonResponse_({ ok: true, secured: true, sheet: SHEET_NAME });
    if (payload.action === 'list') return jsonResponse_({ ok: true, records: getRecords_() });
    if (payload.action === 'add' && payload.record) return jsonResponse_(addRecord_(payload.record));
    if (payload.action === 'delete' && payload.id) return jsonResponse_(deleteRecord_(payload.id));
    return jsonResponse_({ ok: false, error: 'Acción no reconocida' });
  } catch (err) {
    return jsonResponse_({ ok: false, error: String(err) });
  }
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
      scriptUrl: '',
      driveSecret: '',
      pinEnabled: true,
      privacyMode: true,
      pin: '1234',
      lateAlertEnabled: true,
      lateCutoff: '09:10',
      lateMonthlyLimit: 5,
      classroomAlertsEnabled: true,
      classroomChannelId: ''
    },
    adminUnlocked: false,
    quickAlertGroup: 'A',
    quickAlertDestination: 'Secretaría / Conserjería',
    liveAlerts: [],
    livePresenceDocs: [],
    alertsConnStatus: 'connecting',
    lastConfirmedAlertId: '',
    alertsDayIso: '',
    unsubSchoolAlerts: null,
    unsubSchoolPresence: null,
    presenceTickTimer: null,
    firestoreRulesText: '',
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
    tabBtnAvisos: $('tabBtnAvisos'),
    tabBtnHistorial: $('tabBtnHistorial'),
    navAvisosLockIcon: $('navAvisosLockIcon'),
    pendingAlertsBadge: $('pendingAlertsBadge'),
    navHistorialLockIcon: $('navHistorialLockIcon'),
    todayCountBadge: $('todayCountBadge'),
    viewRegistro: $('viewRegistro'),
    viewAvisos: $('viewAvisos'),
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
    salidaAlertStrip: $('salidaAlertStrip'),
    salidaCoursePresencePill: $('salidaCoursePresencePill'),
    salidaAlertPreview: $('salidaAlertPreview'),
    salidaAlertSwitchWrap: $('salidaAlertSwitchWrap'),
    toggleNotifyThisExit: $('toggleNotifyThisExit'),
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

    avisosConnPill: $('avisosConnPill'),
    avisosConnLabel: $('avisosConnLabel'),
    btnOpenClassroomLinks: $('btnOpenClassroomLinks'),
    avisosRulesWarning: $('avisosRulesWarning'),
    btnOpenRulesInSettings: $('btnOpenRulesInSettings'),
    quickAlertForm: $('quickAlertForm'),
    quickAlertStudent: $('quickAlertStudent'),
    quickStudentSuggestions: $('quickStudentSuggestions'),
    quickAlertMaskedPreview: $('quickAlertMaskedPreview'),
    quickCourseRow: $('quickCourseRow'),
    quickAlertCourse: $('quickAlertCourse'),
    quickGroupSegmented: $('quickGroupSegmented'),
    quickCourseOnlineBadge: $('quickCourseOnlineBadge'),
    quickAlertDestGroup: $('quickAlertDestGroup'),
    btnSendQuickAlert: $('btnSendQuickAlert'),
    todayAlertsTitle: $('todayAlertsTitle'),
    todayAlertsCounterPill: $('todayAlertsCounterPill'),
    todayAlertsList: $('todayAlertsList'),
    onlineClassroomsSummary: $('onlineClassroomsSummary'),
    classroomsPresenceGrid: $('classroomsPresenceGrid'),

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
    toggleClassroomAlertsEnabled: $('toggleClassroomAlertsEnabled'),
    inputClassroomChannel: $('inputClassroomChannel'),
    settingsAlertsStatus: $('settingsAlertsStatus'),
    btnOpenLinksFromSettings: $('btnOpenLinksFromSettings'),
    btnRegenerateChannel: $('btnRegenerateChannel'),
    firestoreRulesDetails: $('firestoreRulesDetails'),
    btnCopyFirestoreRules: $('btnCopyFirestoreRules'),
    firestoreRulesPreview: $('firestoreRulesPreview'),
    inputScriptUrl: $('inputScriptUrl'),
    inputDriveSecret: $('inputDriveSecret'),
    btnToggleDriveSecret: $('btnToggleDriveSecret'),
    btnGenerateDriveSecret: $('btnGenerateDriveSecret'),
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

    classroomLinksModal: $('classroomLinksModal'),
    btnCopyQuickSchoolLink: $('btnCopyQuickSchoolLink'),
    schoolPickerQrBox: $('schoolPickerQrBox'),
    btnCopySchoolPickerLink: $('btnCopySchoolPickerLink'),
    linkOpenSchoolPicker: $('linkOpenSchoolPicker'),
    btnCloseClassroomLinks: $('btnCloseClassroomLinks'),
    btnCopyAllClassroomLinks: $('btnCopyAllClassroomLinks'),
    btnPrintClassroomQrs: $('btnPrintClassroomQrs'),
    classroomLinksGrid: $('classroomLinksGrid'),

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

  function getDriveSecret() {
    return String(state.settings.driveSecret || '').trim();
  }

  async function postToDriveScript(url, payload) {
    const res = await fetch(url, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(payload)
    });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const data = await res.json().catch(() => ({ ok: true }));
    return data;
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
        const data = await postToDriveScript(state.settings.scriptUrl.trim(), {
          action: 'add',
          secret: getDriveSecret(),
          record
        });
        if (!data || data.ok === false) {
          throw new Error((data && data.error) || 'Error al guardar en Drive');
        }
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
        await postToDriveScript(state.settings.scriptUrl.trim(), {
          action: 'delete',
          secret: getDriveSecret(),
          id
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
      const scriptUrl = state.settings.scriptUrl.trim();
      const secret = getDriveSecret();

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
          const data = await postToDriveScript(scriptUrl, {
            action: 'add',
            secret,
            record: rec
          });
          if (!data || data.ok === false) {
            const err = new Error((data && data.error) || 'Error al subir registro');
            if (data && data.code === 401) err.authError = true;
            throw err;
          }
        }
        rec.synced = true;
      }

      // 2. Descargar historial compartido desde Drive (POST autenticado con API_SECRET)
      let remoteRecords = [];
      if (state.isNativeAppsScript) {
        remoteRecords = await new Promise((resolve, reject) => {
          window.google.script.run
            .withSuccessHandler(resolve)
            .withFailureHandler(reject)
            .apiListRecords();
        });
      } else {
        const listRes = await postToDriveScript(scriptUrl, {
          action: 'list',
          secret
        });
        if (listRes && listRes.code === 401) {
          const err = new Error(listRes.error || 'Clave secreta de Drive incorrecta');
          err.authError = true;
          throw err;
        }
        if (listRes && listRes.ok && Array.isArray(listRes.records)) {
          remoteRecords = listRes.records;
        } else if (!secret && listRes && listRes.ok === false) {
          // Compatibilidad temporal con instalaciones antiguas de Code.gs sin clave
          const url = new URL(scriptUrl);
          url.searchParams.set('action', 'list');
          const res = await fetch(url.toString());
          if (!res.ok) throw new Error(`HTTP ${res.status}`);
          const data = await res.json();
          if (Array.isArray(data.records)) {
            remoteRecords = data.records;
          }
        } else if (listRes && listRes.ok === false) {
          throw new Error(listRes.error || 'No se pudo consultar el historial de Drive');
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
        showToast('Sincronizado con Google Drive');
      }
    } catch (err) {
      console.warn('Error en sincronización:', err);
      if (showFeedback) {
        showToast(
          err && err.authError
            ? 'Clave secreta de Drive incorrecta. Revísala en Ajustes.'
            : 'No se pudo conectar con Drive. Revisa la URL y clave en Ajustes.'
        );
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
    updateSalidaAlertStripUI();
  }

  const ALL_GROUPS = ['A', 'B', 'C', 'D'];

  function getActiveGroups() {
    const count = Math.max(1, Math.min(4, Number(state.settings.lines) || 2));
    return count === 1 ? [] : ALL_GROUPS.slice(0, count);
  }

  function getAllConfiguredClassrooms() {
    const enabledStages = Array.isArray(state.settings.stages) && state.settings.stages.length > 0
      ? state.settings.stages
      : ['infantil', 'primaria'];
    const groups = getActiveGroups();
    const list = [];
    for (const key of ['infantil', 'primaria', 'eso', 'bachillerato']) {
      if (!enabledStages.includes(key)) continue;
      const cfg = STAGE_COURSES[key];
      for (const course of cfg.courses) {
        if (groups.length === 0) {
          list.push(course);
        } else {
          for (const g of groups) {
            list.push(`${course} ${g}`);
          }
        }
      }
    }
    return list;
  }

  function renderCourseAndGroupControls() {
    const enabledStages = Array.isArray(state.settings.stages) && state.settings.stages.length > 0
      ? state.settings.stages
      : ['infantil', 'primaria'];
    const prevCourse = dom.selectCourse.value;
    const prevQuickCourse = dom.quickAlertCourse ? dom.quickAlertCourse.value : '';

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

    if (dom.quickAlertCourse) {
      dom.quickAlertCourse.innerHTML = `<option value="">Curso…</option>${optgroupsHtml}`;
      if (Array.from(dom.quickAlertCourse.options).some((o) => o.value === prevQuickCourse)) {
        dom.quickAlertCourse.value = prevQuickCourse;
      }
    }

    const groups = getActiveGroups();
    if (groups.length === 0) {
      dom.courseRow.classList.add('is-single-line');
      dom.groupSegmented.hidden = true;
      state.group = '';
      if (dom.quickCourseRow) dom.quickCourseRow.classList.add('is-single-line');
      if (dom.quickGroupSegmented) dom.quickGroupSegmented.hidden = true;
      state.quickAlertGroup = '';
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

      if (dom.quickCourseRow && dom.quickGroupSegmented) {
        dom.quickCourseRow.classList.remove('is-single-line');
        dom.quickGroupSegmented.hidden = false;
        if (!groups.includes(state.quickAlertGroup)) state.quickAlertGroup = groups[0];
        dom.quickGroupSegmented.innerHTML = groups
          .map(
            (g) => `<button type="button" class="group-seg-btn${g === state.quickAlertGroup ? ' is-selected' : ''}" data-qgroup="${g}" aria-pressed="${g === state.quickAlertGroup}">${g}</button>`
          )
          .join('');
        dom.quickGroupSegmented.querySelectorAll('.group-seg-btn').forEach((btn) => {
          btn.addEventListener('click', () => selectQuickAlertGroup(btn.dataset.qgroup));
        });
      }
    }

    updateSalidaAlertStripUI();
    updateQuickCoursePresenceBadge();
    renderClassroomsPresenceGrid();
  }

  function selectGroup(value) {
    const groups = getActiveGroups();
    if (groups.length === 0) {
      state.group = '';
      updateSalidaAlertStripUI();
      return;
    }
    state.group = groups.includes(value) ? value : groups[0];
    dom.groupSegmented.querySelectorAll('.group-seg-btn').forEach((btn) => {
      const active = btn.dataset.group === state.group;
      btn.classList.toggle('is-selected', active);
      btn.setAttribute('aria-pressed', String(active));
    });
    updateSalidaAlertStripUI();
  }

  function selectQuickAlertGroup(value) {
    const groups = getActiveGroups();
    if (groups.length === 0) {
      state.quickAlertGroup = '';
      updateQuickCoursePresenceBadge();
      return;
    }
    state.quickAlertGroup = groups.includes(value) ? value : groups[0];
    if (dom.quickGroupSegmented) {
      dom.quickGroupSegmented.querySelectorAll('.group-seg-btn').forEach((btn) => {
        const active = btn.dataset.qgroup === state.quickAlertGroup;
        btn.classList.toggle('is-selected', active);
        btn.setAttribute('aria-pressed', String(active));
      });
    }
    updateQuickCoursePresenceBadge();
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
  function isPassLicenseUnlocked() {
    return Boolean(window.AulyaLicense && window.AulyaLicense.isUnlocked());
  }

  function requirePassLicense(reason) {
    if (isPassLicenseUnlocked()) return true;
    if (window.AulyaLicense) window.AulyaLicense.openAuthModal(reason);
    return false;
  }

  async function handleFormSubmit(e) {
    e.preventDefault();
    const demoLimit = (window.AULYA_LICENSE_CONFIG && window.AULYA_LICENSE_CONFIG.demoMaxRecords) || 5;
    if (!isPassLicenseUnlocked() && state.records.length >= demoLimit) {
      requirePassLicense(`Has alcanzado el límite de ${demoLimit} registros del Modo Demo. Activa la licencia de tu centro en esta tablet para registros ilimitados.`);
      return;
    }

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
    const shouldNotifyClassroom =
      record.type === 'salida' &&
      state.settings.classroomAlertsEnabled !== false &&
      window.AulyaClassroomAlerts &&
      (isLocked() || !dom.toggleNotifyThisExit || dom.toggleNotifyThisExit.checked);

    const lateWarning = evaluateLateAlertForRecord(record);
    showConfirmation(record, lateWarning, shouldNotifyClassroom);
    renderAll();

    if (lateWarning) {
      openLateAlertModal(record, lateWarning);
    }

    // Enviar aviso en tiempo real al aula (solo nombre e iniciales RGPD)
    if (shouldNotifyClassroom) {
      const channelId = ensureClassroomChannelId();
      window.AulyaClassroomAlerts.sendAlert({
        channelId,
        studentFullName: record.student,
        course: record.course,
        source: 'salida',
        destination: 'Secretaría / Conserjería',
        recordId: record.id
      })
        .then((res) => {
          if (res && res.alert) {
            record.alertId = res.alert.id;
            state.lastConfirmedAlertId = res.alert.id;
            saveRecords();
          }
          updateReceiptAlertStatusUI(record, res);
          renderHistory();
        })
        .catch(() => {
          updateReceiptAlertStatusUI(record, { ok: false });
        });
    } else {
      state.lastConfirmedAlertId = '';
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

  function showConfirmation(record, lateWarning = null, willNotifyClassroom = false) {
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

    const maskedPreview = window.AulyaClassroomAlerts
      ? window.AulyaClassroomAlerts.maskStudentName(record.student)
      : record.student;

    const rows = [
      ['Alumno/a', record.student],
      ['Curso', record.course],
      ['Familiar', `${record.guardian} (${record.relationship})`],
      ['DNI / NIE', record.dni || '—'],
      ['Movimiento', isEntrada ? 'Entrada al centro' : 'Salida del centro'],
      ['Fecha y hora', `${formatDisplayDate(record.date)} · ${record.time}`],
      ...(record.notes ? [['Observaciones', record.notes]] : []),
      ...(willNotifyClassroom
        ? [['Aviso al aula', `<span id="receiptAlertStatus">🔔 Enviando aviso a ${escapeHtml(record.course)} (${escapeHtml(maskedPreview)})…</span>`]]
        : []),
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
          <span class="receipt-val">${(k === 'Almacenamiento' || k === 'Aviso al aula') ? v : escapeHtml(v)}</span>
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

    const todayIso = toLocalISODate(new Date());

    // Desktop table rows
    dom.recordsTableBody.innerHTML = filtered
      .map((r) => {
        const isEntrada = r.type === 'entrada';
        const lateTag = isLateEntry(r)
          ? `<span class="badge-late" title="Entrada posterior a las ${escapeHtml(getLateCutoff())}">Retraso</span>`
          : '';
        const linkedAlert = (!isEntrada && r.date === todayIso) ? findAlertForRecord(r) : null;
        let alertStatusTag = '';
        if (linkedAlert) {
          if (linkedAlert.status === 'acknowledged') {
            alertStatusTag = `<span class="history-alert-chip is-acknowledged" title="Confirmado en el aula">✓ Ya baja${linkedAlert.acknowledgedTime ? ` ${escapeHtml(linkedAlert.acknowledgedTime)}` : ''}</span>`;
          } else if (linkedAlert.status === 'pending') {
            alertStatusTag = `<span class="history-alert-chip is-pending" title="Esperando confirmación en el aula">🔔 Avisado</span>`;
          }
        }
        const notifyRowBtn = (!isEntrada && r.date === todayIso && window.AulyaClassroomAlerts)
          ? `<button type="button" class="row-notify-btn" data-notify-rec-id="${escapeHtml(r.id)}" title="Enviar o reenviar aviso al aula">${linkedAlert && linkedAlert.status === 'pending' ? 'Reavisar' : '🔔 Aula'}</button>`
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
            </span>${lateTag}${alertStatusTag}
          </td>
          <td class="cell-primary">${escapeHtml(r.student)}</td>
          <td><span class="badge badge-course">${escapeHtml(r.course)}</span></td>
          <td>${escapeHtml(r.guardian)}</td>
          <td class="cell-dni">${escapeHtml(r.dni || '—')}</td>
          <td>${escapeHtml(r.relationship)}</td>
          <td>${sigCellHtml}</td>
          <td><div class="cell-note" title="${escapeHtml(r.notes || '')}">${escapeHtml(r.notes || '—')}</div></td>
          <td>${syncHtml}</td>
          <td style="white-space: nowrap;">
            ${notifyRowBtn}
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
        const linkedAlert = (!isEntrada && r.date === todayIso) ? findAlertForRecord(r) : null;
        const alertTag = linkedAlert
          ? (linkedAlert.status === 'acknowledged'
              ? `<span class="history-alert-chip is-acknowledged">✓ Ya baja</span>`
              : (linkedAlert.status === 'pending' ? `<span class="history-alert-chip is-pending">🔔 Avisado</span>` : ''))
          : '';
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
              </span>${lateTag}${alertTag}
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

    // Attach classroom re-notify listeners
    dom.recordsTableBody.querySelectorAll('[data-notify-rec-id]').forEach((btn) => {
      btn.addEventListener('click', async () => {
        const rec = state.records.find((r) => r.id === btn.dataset.notifyRecId);
        if (!rec || !window.AulyaClassroomAlerts) return;
        const linked = findAlertForRecord(rec);
        const channelId = ensureClassroomChannelId();
        if (linked && linked.status === 'pending') {
          await window.AulyaClassroomAlerts.remindAlert({
            channelId,
            alertId: linked.id,
            currentRemindCount: linked.remindCount || 0
          });
          showToast(`Reaviso enviado a ${rec.course}`);
        } else {
          const res = await window.AulyaClassroomAlerts.sendAlert({
            channelId,
            studentFullName: rec.student,
            course: rec.course,
            source: 'salida',
            destination: 'Secretaría / Conserjería',
            recordId: rec.id
          });
          if (res && res.alert) {
            rec.alertId = res.alert.id;
            saveRecords();
          }
          showToast(`Aviso enviado a ${rec.course} (${window.AulyaClassroomAlerts.maskStudentName(rec.student)})`);
        }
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
    const isDefaultBrand = !state.settings.schoolName || state.settings.schoolName === 'Control Escolar' || state.settings.schoolName === 'Aulya Pass';
    const displayName = isDefaultBrand ? 'Aulya Pass' : state.settings.schoolName;
    if (isDefaultBrand) {
      dom.schoolNameDisplay.classList.add('is-aulya-brand');
      dom.schoolNameDisplay.innerHTML = 'Aulya <em class="brand-sub-tag">PASS</em>';
    } else {
      dom.schoolNameDisplay.classList.remove('is-aulya-brand');
      dom.schoolNameDisplay.textContent = displayName;
    }
    const brandSub = document.getElementById('brandSubtitle');
    if (brandSub) brandSub.textContent = isDefaultBrand ? 'Entradas y salidas' : 'Aulya Pass · Entradas y salidas';
    renderCourseFilterOptions();
    renderRecentToday();
    renderHistory();
    updateDriveStatusUI();
    updateSecurityUI();
    updateSalidaAlertStripUI();
    renderLiveAlertsPanel();
    renderClassroomsPresenceGrid();
    if (window.AULYA_LICENSE_CONFIG) {
      const demoLimit = window.AULYA_LICENSE_CONFIG.demoMaxRecords || 5;
      window.AULYA_LICENSE_CONFIG.getDemoBannerText = () =>
        `${state.records.length}/${demoLimit} registros locales de prueba · Drive y Excel requieren licencia de centro`;
    }
    if (window.AulyaLicense) window.AulyaLicense.refreshBanner();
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

    if (dom.navAvisosLockIcon) dom.navAvisosLockIcon.hidden = !locked;
    dom.navHistorialLockIcon.hidden = !locked;
    dom.todayCountBadge.hidden = locked;
    dom.btnLockSession.hidden = !(state.settings.pinEnabled && state.adminUnlocked);
    dom.recentTodayCard.hidden = privateMode;
    dom.privacyFooter.hidden = !locked;
    dom.btnGoToHistoryFromConfirm.hidden = locked;
    updateSalidaAlertStripUI();
    updatePendingAlertsBadge();
  }

  function lockAdminSession(silent = false) {
    state.adminUnlocked = false;
    closeSettingsModal();
    closeSignatureModal();
    closeClassroomLinksModal();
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
    const isAvisos = tab === 'avisos';
    const isHist = tab === 'historial';

    dom.tabBtnRegistro.classList.toggle('is-active', isReg);
    dom.tabBtnRegistro.setAttribute('aria-selected', String(isReg));
    if (dom.tabBtnAvisos) {
      dom.tabBtnAvisos.classList.toggle('is-active', isAvisos);
      dom.tabBtnAvisos.setAttribute('aria-selected', String(isAvisos));
    }
    dom.tabBtnHistorial.classList.toggle('is-active', isHist);
    dom.tabBtnHistorial.setAttribute('aria-selected', String(isHist));

    dom.viewRegistro.hidden = !isReg;
    if (dom.viewAvisos) dom.viewAvisos.hidden = !isAvisos;
    dom.viewHistorial.hidden = !isHist;

    if (isReg) {
      setTimeout(resizeSignatureCanvas, 30);
    } else if (isAvisos) {
      renderLiveAlertsPanel();
      renderClassroomsPresenceGrid();
      updateQuickCoursePresenceBadge();
    } else {
      renderHistory();
    }
  }

  function switchTab(tab) {
    if (tab === 'historial') {
      requirePinThen(() => applyTabView('historial'), 'Introduce el PIN para ver el historial del centro');
      return;
    }
    if (tab === 'avisos') {
      requirePinThen(() => applyTabView('avisos'), 'Introduce el PIN para abrir el panel de avisos a aulas');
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
    dom.appsScriptSnippet.textContent = buildAppsScriptCode();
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
      if (typeof payload.scriptUrl === 'string') {
        state.settings.scriptUrl = payload.scriptUrl.trim();
      }
      if (typeof payload.driveSecret === 'string') {
        state.settings.driveSecret = payload.driveSecret.trim();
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
      if (typeof payload.classroomAlertsEnabled === 'boolean') {
        state.settings.classroomAlertsEnabled = payload.classroomAlertsEnabled;
      }
      if (
        typeof payload.classroomChannelId === 'string' &&
        window.AulyaClassroomAlerts &&
        window.AulyaClassroomAlerts.isValidChannelId(payload.classroomChannelId)
      ) {
        state.settings.classroomChannelId = payload.classroomChannelId.trim();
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

  function openSettingsModal(expandFirestoreRules = false) {
    requirePinThen(() => {
      dom.inputSchoolName.value = (!state.settings.schoolName || state.settings.schoolName === 'Control Escolar') ? 'Aulya Pass' : state.settings.schoolName;
      dom.inputScriptUrl.value = state.settings.scriptUrl || '';
      if (!state.settings.scriptUrl.trim() && !String(state.settings.driveSecret || '').trim()) {
        ensureDriveSecret();
      }
      if (dom.inputDriveSecret) {
        dom.inputDriveSecret.value = state.settings.driveSecret || '';
        dom.inputDriveSecret.type = 'password';
      }
      if (dom.btnToggleDriveSecret) {
        dom.btnToggleDriveSecret.textContent = 'Ver';
      }
      dom.togglePinEnabled.checked = Boolean(state.settings.pinEnabled);
      dom.togglePrivacyMode.checked = Boolean(state.settings.privacyMode);
      dom.toggleLateAlertEnabled.checked = state.settings.lateAlertEnabled !== false;
      dom.inputLateCutoff.value = getLateCutoff();
      dom.inputLateLimit.value = String(getLateMonthlyLimit());
      if (dom.toggleClassroomAlertsEnabled) {
        dom.toggleClassroomAlertsEnabled.checked = state.settings.classroomAlertsEnabled !== false;
      }
      if (dom.inputClassroomChannel) {
        dom.inputClassroomChannel.value = ensureClassroomChannelId();
      }
      if (dom.firestoreRulesDetails) {
        dom.firestoreRulesDetails.open = Boolean(expandFirestoreRules);
      }
      loadFirestoreRulesPreview();
      updateAlertsConnectionUI(state.alertsConnStatus);
      dom.inputNewPin.value = '';
      dom.inputConfirmPin.value = '';
      dom.pinChangeMsg.textContent = '';
      syncSettingsSchoolControlsUI();
      refreshSettingsDriveSnippetUI();
      if (isDriveConnected()) {
        dom.driveConnectionMsg.textContent = getDriveSecret()
          ? 'Conexión activa y protegida con clave secreta (RGPD).'
          : 'Conexión activa con versión antigua de Code.gs (sin clave). Pulsa "Generar", actualiza Code.gs en Apps Script y pulsa "Conectar y probar" para blindar tus registros.';
      } else {
        dom.driveConnectionMsg.textContent = 'Actualmente los registros se guardan en el dispositivo. Conecta Google Apps Script para guardarlos automáticamente en la carpeta de Drive de este colegio.';
      }
      updateDriveStatusUI();
      dom.settingsModal.hidden = false;
    }, 'Introduce el PIN para abrir los ajustes');
  }

  function closeSettingsModal() {
    dom.settingsModal.hidden = true;
  }

  // ========================================================================
  // Avisos a Aulas en Tiempo Real (Firebase Firestore · RGPD Iniciales)
  // ========================================================================
  function ensureClassroomChannelId() {
    const api = window.AulyaClassroomAlerts;
    if (!api) return '';
    if (api.isValidChannelId(state.settings.classroomChannelId)) {
      return state.settings.classroomChannelId;
    }
    state.settings.classroomChannelId = api.generateChannelId();
    saveSettings();
    return state.settings.classroomChannelId;
  }

  function getOnlineClassroomsMap() {
    if (!window.AulyaClassroomAlerts) return new Map();
    return window.AulyaClassroomAlerts.computeOnlineMap(state.livePresenceDocs, Date.now());
  }

  function formatPresenceDevicesLabel(entry) {
    if (!entry || !entry.devices || entry.devices.length === 0) return 'Sin pantalla abierta';
    const api = window.AulyaClassroomAlerts;
    if (entry.devices.length === 1) {
      return api.getDeviceTypeLabel(entry.devices[0].deviceType);
    }
    const labels = Array.from(new Set(entry.devices.map((d) => api.getDeviceTypeLabel(d.deviceType))));
    return `${entry.devices.length} pantallas (${labels.join(' + ')})`;
  }

  function findAlertForRecord(record) {
    if (!record) return null;
    if (record.alertId) {
      const byId = state.liveAlerts.find((a) => a.id === record.alertId);
      if (byId) return byId;
    }
    return state.liveAlerts.find((a) => a.recordId && a.recordId === record.id) || null;
  }

  function updatePendingAlertsBadge() {
    if (!dom.pendingAlertsBadge) return;
    const locked = isLocked();
    const pendingCount = state.liveAlerts.filter((a) => a.status === 'pending').length;
    dom.pendingAlertsBadge.textContent = String(pendingCount);
    dom.pendingAlertsBadge.hidden = locked || pendingCount === 0;
  }

  function updateAlertsConnectionUI(status) {
    state.alertsConnStatus = status || 'connecting';
    if (dom.avisosConnPill && dom.avisosConnLabel) {
      dom.avisosConnPill.classList.remove('is-online', 'is-error');
      if (status === 'connected') {
        dom.avisosConnPill.classList.add('is-online');
        dom.avisosConnLabel.textContent = 'Tiempo real activo';
      } else if (status === 'permission-denied') {
        dom.avisosConnPill.classList.add('is-error');
        dom.avisosConnLabel.textContent = 'Reglas Firestore pendientes';
      } else if (status === 'local') {
        dom.avisosConnLabel.textContent = 'Modo local (esperando nube)';
      } else if (status === 'error') {
        dom.avisosConnPill.classList.add('is-error');
        dom.avisosConnLabel.textContent = 'Solo modo local';
      } else {
        dom.avisosConnLabel.textContent = 'Conectando…';
      }
    }
    if (dom.avisosRulesWarning) {
      dom.avisosRulesWarning.hidden = status !== 'permission-denied';
    }
    if (dom.settingsAlertsStatus) {
      dom.settingsAlertsStatus.textContent =
        status === 'connected'
          ? '✓ Tiempo real activo'
          : (status === 'permission-denied'
              ? 'Faltan reglas en Firestore'
              : (status === 'error' ? 'Sin conexión' : 'Conectando…'));
    }
  }

  function updateSalidaAlertStripUI() {
    if (!dom.salidaAlertStrip || !window.AulyaClassroomAlerts) return;
    const enabled = state.settings.classroomAlertsEnabled !== false;
    const isSalida = state.movementType === 'salida';
    dom.salidaAlertStrip.hidden = !(enabled && isSalida);
    if (dom.salidaAlertStrip.hidden) return;

    if (dom.salidaAlertSwitchWrap) {
      dom.salidaAlertSwitchWrap.hidden = isLocked();
    }

    const rawStudent = (dom.inputStudent && dom.inputStudent.value || '').trim();
    const masked = rawStudent ? window.AulyaClassroomAlerts.maskStudentName(rawStudent) : '';
    if (dom.salidaAlertPreview) {
      dom.salidaAlertPreview.textContent = masked
        ? `En el aula aparecerá: «${masked}» (solo iniciales RGPD)`
        : 'En el aula se mostrará solo nombre e iniciales (RGPD).';
    }

    const courseBase = (dom.selectCourse && dom.selectCourse.value || '').trim();
    const group = getActiveGroups().length > 0 ? state.group : '';
    const courseFull = courseBase ? (group ? `${courseBase} ${group}` : courseBase) : '';
    if (dom.salidaCoursePresencePill) {
      if (!courseFull) {
        dom.salidaCoursePresencePill.hidden = true;
      } else {
        const slug = window.AulyaClassroomAlerts.slugifyCourse(courseFull);
        const onlineEntry = getOnlineClassroomsMap().get(slug);
        dom.salidaCoursePresencePill.hidden = false;
        dom.salidaCoursePresencePill.classList.toggle('is-online', Boolean(onlineEntry));
        dom.salidaCoursePresencePill.classList.toggle('is-offline', !onlineEntry);
        dom.salidaCoursePresencePill.textContent = onlineEntry
          ? `🟢 ${courseFull} conectada`
          : `⚪ ${courseFull} sin pantalla abierta`;
      }
    }
  }

  function updateQuickCoursePresenceBadge() {
    if (!dom.quickCourseOnlineBadge || !window.AulyaClassroomAlerts) return;
    const courseBase = (dom.quickAlertCourse && dom.quickAlertCourse.value || '').trim();
    const group = getActiveGroups().length > 0 ? state.quickAlertGroup : '';
    const courseFull = courseBase ? (group ? `${courseBase} ${group}` : courseBase) : '';
    if (!courseFull) {
      dom.quickCourseOnlineBadge.hidden = true;
      return;
    }
    const slug = window.AulyaClassroomAlerts.slugifyCourse(courseFull);
    const onlineEntry = getOnlineClassroomsMap().get(slug);
    dom.quickCourseOnlineBadge.hidden = false;
    dom.quickCourseOnlineBadge.classList.toggle('is-online', Boolean(onlineEntry));
    dom.quickCourseOnlineBadge.classList.toggle('is-offline', !onlineEntry);
    dom.quickCourseOnlineBadge.textContent = onlineEntry
      ? `🟢 Conectada · ${formatPresenceDevicesLabel(onlineEntry)}`
      : '⚪ Sin pantalla abierta';
  }

  function updateReceiptAlertStatusUI(record, sendRes) {
    const el = document.getElementById('receiptAlertStatus');
    if (!el) return;
    const live = state.liveAlerts.find((a) => a.id === state.lastConfirmedAlertId) || (record && findAlertForRecord(record));
    if (live && live.status === 'acknowledged') {
      el.innerHTML = `<strong style="color: var(--accent-green-text);">✓ Confirmado por ${escapeHtml(live.course)} · Ya baja (${escapeHtml(live.acknowledgedTime || '')})</strong>`;
      return;
    }
    if (sendRes && !sendRes.ok && sendRes.code === 'permission-denied') {
      el.textContent = 'Aviso en modo local (falta activar reglas Firestore)';
      return;
    }
    if (live) {
      el.innerHTML = `🔔 Enviado a <strong>${escapeHtml(live.course)}</strong> (${escapeHtml(live.studentShort)}) · Esperando confirmación…`;
    } else if (record) {
      el.textContent = `🔔 Enviado a ${record.course}`;
    }
  }

  function renderQuickStudentSuggestions() {
    if (!dom.quickStudentSuggestions || !dom.quickAlertStudent) return;
    const query = dom.quickAlertStudent.value.trim().toLowerCase();
    if (dom.quickAlertMaskedPreview && window.AulyaClassroomAlerts) {
      const masked = window.AulyaClassroomAlerts.maskStudentName(dom.quickAlertStudent.value);
      dom.quickAlertMaskedPreview.textContent = masked ? `En aula: ${masked}` : '';
      dom.quickAlertMaskedPreview.hidden = !masked;
    }
    if (query.length < 2) {
      dom.quickStudentSuggestions.hidden = true;
      return;
    }
    const matches = getUniqueStudents()
      .filter((item) => item.student.toLowerCase().includes(query))
      .slice(0, 5);
    if (matches.length === 0) {
      dom.quickStudentSuggestions.hidden = true;
      return;
    }
    dom.quickStudentSuggestions.innerHTML = matches
      .map(
        (m, idx) => `
        <button type="button" class="autocomplete-item" data-qidx="${idx}">
          <span>${escapeHtml(m.student)}</span>
          <span class="autocomplete-sub">${escapeHtml(m.course)}</span>
        </button>`
      )
      .join('');
    dom.quickStudentSuggestions.hidden = false;

    dom.quickStudentSuggestions.querySelectorAll('.autocomplete-item').forEach((btn, idx) => {
      btn.addEventListener('mousedown', (e) => {
        e.preventDefault();
        const chosen = matches[idx];
        dom.quickAlertStudent.value = chosen.student;
        if (dom.quickAlertMaskedPreview && window.AulyaClassroomAlerts) {
          const masked = window.AulyaClassroomAlerts.maskStudentName(chosen.student);
          dom.quickAlertMaskedPreview.textContent = `En aula: ${masked}`;
          dom.quickAlertMaskedPreview.hidden = !masked;
        }
        const parsed = parseCourseAndGroup(chosen.course);
        if (Array.from(dom.quickAlertCourse.options).some((opt) => opt.value === parsed.course)) {
          dom.quickAlertCourse.value = parsed.course;
          selectQuickAlertGroup(parsed.group);
        }
        dom.quickStudentSuggestions.hidden = true;
      });
    });
  }

  function renderLiveAlertsPanel() {
    if (!dom.todayAlertsList) return;
    updatePendingAlertsBadge();

    const list = state.liveAlerts || [];
    const pendingCount = list.filter((a) => a.status === 'pending').length;
    if (dom.todayAlertsCounterPill) {
      dom.todayAlertsCounterPill.textContent = pendingCount > 0
        ? `${pendingCount} pendiente${pendingCount === 1 ? '' : 's'} · ${list.length} hoy`
        : `${list.length} hoy`;
    }

    if (list.length === 0) {
      dom.todayAlertsList.innerHTML =
        '<div style="font-size: 13.5px; color: var(--text-tertiary); padding: 14px 4px; text-align: center;">Hoy todavía no se ha enviado ningún aviso a las aulas.</div>';
      return;
    }

    dom.todayAlertsList.innerHTML = list
      .map((a) => {
        const isPending = a.status === 'pending';
        const isAck = a.status === 'acknowledged';
        const stateClass = isPending ? 'is-pending' : (isAck ? 'is-acknowledged' : 'is-cancelled');
        const stateText = isPending
          ? `🟡 Esperando al aula…${a.remindCount > 0 ? ` (reaviso ${a.remindCount})` : ''}`
          : (isAck
              ? `🟢 Visto · Ya baja${a.acknowledgedTime ? ` (${a.acknowledgedTime})` : ''}`
              : '⚪ Cancelado');
        const sourceBadge = a.source === 'rapido' ? 'Rápido' : 'Salida';
        const actionsHtml = isPending
          ? `<div class="live-alert-actions">
               <button type="button" class="mini-action-btn" data-remind-alert="${escapeHtml(a.id)}">🔔 Reavisar</button>
               <button type="button" class="mini-action-btn is-danger" data-cancel-alert="${escapeHtml(a.id)}">Cancelar</button>
             </div>`
          : '';

        return `
          <div class="live-alert-item ${stateClass}">
            <div class="live-alert-top">
              <span class="live-alert-student">${escapeHtml(a.studentShort)}</span>
              <span class="badge badge-course">${escapeHtml(a.course)}</span>
            </div>
            <div class="live-alert-meta">
              <span style="font-variant-numeric: tabular-nums; font-weight: 600;">${escapeHtml(a.time || '')}</span>
              <span>·</span>
              <span>${escapeHtml(a.destination || 'Secretaría / Conserjería')}</span>
              <span>·</span>
              <span>${escapeHtml(sourceBadge)}</span>
            </div>
            <div class="live-alert-footer">
              <span class="alert-state-pill ${stateClass}">${escapeHtml(stateText)}</span>
              ${actionsHtml}
            </div>
          </div>`;
      })
      .join('');

    dom.todayAlertsList.querySelectorAll('[data-remind-alert]').forEach((btn) => {
      btn.addEventListener('click', async () => {
        const id = btn.dataset.remindAlert;
        const alert = state.liveAlerts.find((a) => a.id === id);
        if (!alert || !window.AulyaClassroomAlerts) return;
        await window.AulyaClassroomAlerts.remindAlert({
          channelId: ensureClassroomChannelId(),
          alertId: id,
          currentRemindCount: alert.remindCount || 0
        });
        showToast(`Reaviso enviado a ${alert.course}`);
      });
    });

    dom.todayAlertsList.querySelectorAll('[data-cancel-alert]').forEach((btn) => {
      btn.addEventListener('click', async () => {
        const id = btn.dataset.cancelAlert;
        if (!window.AulyaClassroomAlerts) return;
        await window.AulyaClassroomAlerts.cancelAlert({
          channelId: ensureClassroomChannelId(),
          alertId: id
        });
        showToast('Aviso cancelado');
      });
    });
  }

  function renderClassroomsPresenceGrid() {
    if (!dom.classroomsPresenceGrid || !window.AulyaClassroomAlerts) return;
    const api = window.AulyaClassroomAlerts;
    const classrooms = getAllConfiguredClassrooms();
    const onlineMap = getOnlineClassroomsMap();
    const channelId = ensureClassroomChannelId();
    const schoolName = (!state.settings.schoolName || state.settings.schoolName === 'Control Escolar')
      ? 'Aulya Pass'
      : state.settings.schoolName;

    let onlineCount = 0;
    dom.classroomsPresenceGrid.innerHTML = classrooms
      .map((course) => {
        const slug = api.slugifyCourse(course);
        const entry = onlineMap.get(slug);
        const isOnline = Boolean(entry);
        if (isOnline) onlineCount += 1;
        const subText = isOnline ? formatPresenceDevicesLabel(entry) : 'Sin pantalla abierta';
        const url = api.buildClassroomUrl({ channelId, course, schoolName });
        return `
          <div class="presence-tile${isOnline ? ' is-online' : ''}">
            <div class="presence-tile-head">
              <span class="presence-dot" aria-hidden="true"></span>
              <span class="presence-tile-name" title="${escapeHtml(course)}">${escapeHtml(course)}</span>
            </div>
            <div class="presence-tile-sub">${escapeHtml(subText)}</div>
            <div class="presence-tile-actions">
              <button type="button" class="mini-action-btn" data-copy-aula-url="${escapeHtml(url)}" data-copy-aula-name="${escapeHtml(course)}">Copiar enlace</button>
              <a class="mini-action-btn" href="${escapeHtml(url)}" target="_blank" rel="noopener noreferrer" style="text-decoration:none;display:inline-flex;align-items:center;">Abrir ↗</a>
            </div>
          </div>`;
      })
      .join('');

    if (dom.onlineClassroomsSummary) {
      dom.onlineClassroomsSummary.textContent = `${onlineCount} de ${classrooms.length} aulas conectadas`;
      dom.onlineClassroomsSummary.classList.toggle('has-online', onlineCount > 0);
    }

    dom.classroomsPresenceGrid.querySelectorAll('[data-copy-aula-url]').forEach((btn) => {
      btn.addEventListener('click', async () => {
        const url = btn.dataset.copyAulaUrl;
        const name = btn.dataset.copyAulaName;
        try {
          await navigator.clipboard.writeText(url);
          showToast(`Enlace de ${name} copiado`);
        } catch {
          prompt(`Copia el enlace del aula ${name}:`, url);
        }
      });
    });
  }

  function getSchoolPickerUrl() {
    const api = window.AulyaClassroomAlerts;
    if (!api) return '';
    const channelId = ensureClassroomChannelId();
    const schoolName = (!state.settings.schoolName || state.settings.schoolName === 'Control Escolar')
      ? 'Aulya Pass'
      : state.settings.schoolName;
    return api.buildSchoolPickerUrl({
      channelId,
      schoolName,
      stages: state.settings.stages,
      lines: state.settings.lines
    });
  }

  async function copySchoolPickerUrl() {
    const url = getSchoolPickerUrl();
    if (!url) return;
    try {
      await navigator.clipboard.writeText(url);
      showToast('Enlace único del claustro copiado · Envíalo por Séneca o correo');
    } catch {
      prompt('Copia este enlace único para todo el claustro:', url);
    }
  }

  function openClassroomLinksModal() {
    if (!dom.classroomLinksModal || !dom.classroomLinksGrid || !window.AulyaClassroomAlerts) return;
    const api = window.AulyaClassroomAlerts;
    const classrooms = getAllConfiguredClassrooms();
    const onlineMap = getOnlineClassroomsMap();
    const channelId = ensureClassroomChannelId();
    const schoolName = (!state.settings.schoolName || state.settings.schoolName === 'Control Escolar')
      ? 'Aulya Pass'
      : state.settings.schoolName;

    const pickerUrl = getSchoolPickerUrl();
    if (dom.linkOpenSchoolPicker) dom.linkOpenSchoolPicker.href = pickerUrl;
    if (dom.schoolPickerQrBox) {
      try {
        dom.schoolPickerQrBox.innerHTML = window.AulyaQR ? window.AulyaQR.toSvg(pickerUrl, { size: 100 }) : '';
      } catch {
        dom.schoolPickerQrBox.innerHTML = '';
      }
    }

    dom.classroomLinksGrid.innerHTML = classrooms
      .map((course) => {
        const url = api.buildClassroomUrl({
          channelId,
          course,
          schoolName,
          stages: state.settings.stages,
          lines: state.settings.lines
        });
        const slug = api.slugifyCourse(course);
        const isOnline = onlineMap.has(slug);
        let qrHtml = '';
        try {
          qrHtml = window.AulyaQR ? window.AulyaQR.toSvg(url, { size: 136 }) : '';
        } catch {
          qrHtml = '';
        }
        return `
          <div class="classroom-qr-card">
            <div class="classroom-qr-title">${escapeHtml(course)}</div>
            <div class="classroom-qr-svg">${qrHtml}</div>
            <div style="font-size: 11.5px; color: var(--text-secondary);">
              ${escapeHtml(schoolName)} · ${isOnline ? '🟢 Conectada' : '⚪ Sin abrir'}
            </div>
            <div class="classroom-qr-actions">
              <button type="button" class="mini-action-btn" data-qr-copy="${escapeHtml(url)}" data-qr-course="${escapeHtml(course)}">Copiar enlace</button>
              <a class="mini-action-btn" href="${escapeHtml(url)}" target="_blank" rel="noopener noreferrer" style="text-decoration:none;display:inline-flex;align-items:center;">Abrir ↗</a>
            </div>
          </div>`;
      })
      .join('');

    dom.classroomLinksGrid.querySelectorAll('[data-qr-copy]').forEach((btn) => {
      btn.addEventListener('click', async () => {
        try {
          await navigator.clipboard.writeText(btn.dataset.qrCopy);
          showToast(`Enlace de ${btn.dataset.qrCourse} copiado`);
        } catch {
          prompt(`Enlace de ${btn.dataset.qrCourse}:`, btn.dataset.qrCopy);
        }
      });
    });

    dom.classroomLinksModal.hidden = false;
  }

  function closeClassroomLinksModal() {
    if (dom.classroomLinksModal) dom.classroomLinksModal.hidden = true;
  }

  async function loadFirestoreRulesPreview() {
    if (!dom.firestoreRulesPreview) return;
    if (state.firestoreRulesText) {
      dom.firestoreRulesPreview.textContent = state.firestoreRulesText;
      return;
    }
    try {
      const res = await fetch('./firestore.rules?v=1');
      if (res.ok) {
        const text = await res.text();
        if (text && text.includes('pass_channels')) {
          state.firestoreRulesText = text;
          dom.firestoreRulesPreview.textContent = text;
          return;
        }
      }
    } catch {}
    state.firestoreRulesText =
      '// Consulta el archivo firestore.rules en el repositorio de Aulya Pass\n' +
      '// y fusiona el bloque match /pass_channels/{channelId} en Firestore Console.';
    dom.firestoreRulesPreview.textContent = state.firestoreRulesText;
  }

  function startClassroomAlertsSync() {
    const api = window.AulyaClassroomAlerts;
    if (!api) return;

    if (typeof state.unsubSchoolAlerts === 'function') state.unsubSchoolAlerts();
    if (typeof state.unsubSchoolPresence === 'function') state.unsubSchoolPresence();
    if (state.presenceTickTimer) clearInterval(state.presenceTickTimer);

    const channelId = ensureClassroomChannelId();
    const todayIso = toLocalISODate(new Date());
    state.alertsDayIso = todayIso;

    state.unsubSchoolAlerts = api.subscribeSchoolAlerts(
      channelId,
      todayIso,
      (alerts) => {
        state.liveAlerts = alerts;
        renderLiveAlertsPanel();
        renderHistory();
        if (state.lastConfirmedAlertId) {
          updateReceiptAlertStatusUI(null, null);
        }
      },
      (status) => {
        updateAlertsConnectionUI(status);
      }
    );

    state.unsubSchoolPresence = api.subscribeSchoolPresence(
      channelId,
      todayIso,
      (docs) => {
        state.livePresenceDocs = docs;
        updateSalidaAlertStripUI();
        updateQuickCoursePresenceBadge();
        renderClassroomsPresenceGrid();
      }
    );

    // Reevaluar cada 20 s si algún aula ha dejado de emitir latido + rollover diario a medianoche
    state.presenceTickTimer = setInterval(() => {
      const currentDay = toLocalISODate(new Date());
      if (currentDay !== state.alertsDayIso) {
        startClassroomAlertsSync();
        return;
      }
      updateSalidaAlertStripUI();
      updateQuickCoursePresenceBadge();
      renderClassroomsPresenceGrid();
    }, 20000);

    // Purga automática RGPD de avisos y presencias de días anteriores (1 vez al día)
    api.purgeExpiredDailyData(channelId, todayIso).catch(() => {});
  }

  async function saveAndTestDriveConnection() {
    const rawUrl = dom.inputScriptUrl.value.trim();
    const rawSecret = dom.inputDriveSecret ? dom.inputDriveSecret.value.trim() : '';
    if (!rawUrl) {
      dom.driveConnectionMsg.textContent = 'Introduce la URL de implementación de Google Apps Script (/exec).';
      return;
    }

    dom.driveConnectionMsg.textContent = 'Comprobando conexión segura con Google Drive…';
    try {
      const data = await postToDriveScript(rawUrl, {
        action: 'ping',
        secret: rawSecret
      });

      if (data && data.code === 401) {
        dom.driveConnectionMsg.textContent =
          'Clave secreta incorrecta. Comprueba que API_SECRET en Code.gs coincide exactamente con la clave de arriba (y recuerda implementar una nueva versión en Apps Script).';
        return;
      }

      let isSecured = Boolean(data && data.ok && data.secured);
      if (!data || !data.ok) {
        // Compatibilidad temporal con Code.gs antiguo (solo si no se introdujo clave)
        if (!rawSecret) {
          const testUrl = new URL(rawUrl);
          testUrl.searchParams.set('action', 'ping');
          const res = await fetch(testUrl.toString());
          if (!res.ok) throw new Error(`HTTP ${res.status}`);
          const legacyData = await res.json();
          if (!legacyData || !legacyData.ok) throw new Error('Respuesta no válida');
          isSecured = false;
        } else {
          throw new Error((data && data.error) || 'Respuesta no válida');
        }
      }

      state.settings.scriptUrl = rawUrl;
      state.settings.driveSecret = rawSecret;
      saveSettings();
      refreshSettingsDriveSnippetUI();
      dom.driveConnectionMsg.textContent = isSecured
        ? 'Conectado y protegido con clave secreta. Sincronizando…'
        : 'Conectado (Code.gs antiguo sin clave). Sincronizando…';
      await syncWithDrive(true);
      dom.driveConnectionMsg.textContent = isSecured
        ? 'Conexión verificada, protegida con clave secreta (RGPD) y sincronizada con Google Drive.'
        : 'Conectado con una versión antigua de Code.gs (sin clave). Te recomendamos pulsar "Generar" y actualizar Code.gs en Apps Script para blindar los registros.';
    } catch (err) {
      dom.driveConnectionMsg.textContent =
        'No se pudo verificar la URL. Asegúrate de desplegar la aplicación web con acceso "Cualquier usuario", copiar la URL terminada en /exec y pegar la misma clave API_SECRET en Code.gs.';
    }
  }

  // ========================================================================
  // Event Binding
  // ========================================================================
  function bindEvents() {
    // Tabs
    dom.tabBtnRegistro.addEventListener('click', () => switchTab('registro'));
    if (dom.tabBtnAvisos) dom.tabBtnAvisos.addEventListener('click', () => switchTab('avisos'));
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
      updateSalidaAlertStripUI();
    });
    dom.inputStudent.addEventListener('blur', () => {
      setTimeout(() => { dom.studentSuggestions.hidden = true; }, 140);
    });

    dom.selectCourse.addEventListener('change', () => {
      dom.selectCourse.classList.remove('is-invalid');
      dom.errorCourse.hidden = true;
      updateSalidaAlertStripUI();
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

    // Export & Sync (gated in Demo Mode)
    dom.btnExportCsv.addEventListener('click', () => {
      if (requirePassLicense('Exportar el historial a Excel (CSV) está disponible con la licencia de tu centro.')) exportToCsv(true);
    });
    dom.btnSettingsExportCsv.addEventListener('click', () => {
      if (requirePassLicense('Exportar a Excel (CSV) está disponible con la licencia de tu centro.')) exportToCsv(false);
    });
    dom.btnExportJson.addEventListener('click', () => {
      if (requirePassLicense('Exportar copias JSON está disponible con la licencia de tu centro.')) exportToJson();
    });
    dom.btnSyncDriveNow.addEventListener('click', () => {
      if (requirePassLicense('La sincronización automática con Google Drive está disponible con la licencia de tu centro.')) syncWithDrive(true);
    });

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
      if (!requirePassLicense('Clonar la configuración entre varias tablets del colegio está disponible con la licencia de tu centro.')) return;
      const cfg = {
        schoolName: state.settings.schoolName,
        stages: state.settings.stages,
        lines: state.settings.lines,
        scriptUrl: state.settings.scriptUrl,
        driveSecret: state.settings.driveSecret || '',
        lateAlertEnabled: state.settings.lateAlertEnabled !== false,
        lateCutoff: getLateCutoff(),
        lateMonthlyLimit: getLateMonthlyLimit(),
        classroomAlertsEnabled: state.settings.classroomAlertsEnabled !== false,
        classroomChannelId: ensureClassroomChannelId()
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

    // Quick Alert Form & Classroom Links / QR Modal
    if (dom.quickAlertStudent) {
      dom.quickAlertStudent.addEventListener('input', renderQuickStudentSuggestions);
      dom.quickAlertStudent.addEventListener('blur', () => {
        setTimeout(() => { if (dom.quickStudentSuggestions) dom.quickStudentSuggestions.hidden = true; }, 140);
      });
    }
    if (dom.quickAlertCourse) {
      dom.quickAlertCourse.addEventListener('change', updateQuickCoursePresenceBadge);
    }
    if (dom.quickAlertDestGroup) {
      dom.quickAlertDestGroup.querySelectorAll('[data-dest]').forEach((btn) => {
        btn.addEventListener('click', () => {
          state.quickAlertDestination = btn.dataset.dest;
          dom.quickAlertDestGroup.querySelectorAll('[data-dest]').forEach((b) => {
            b.classList.toggle('is-selected', b.dataset.dest === state.quickAlertDestination);
          });
        });
      });
    }
    if (dom.quickAlertForm) {
      dom.quickAlertForm.addEventListener('submit', async (e) => {
        e.preventDefault();
        if (!window.AulyaClassroomAlerts) return;
        const studentName = (dom.quickAlertStudent.value || '').trim();
        const courseBase = (dom.quickAlertCourse.value || '').trim();
        const group = getActiveGroups().length > 0 ? state.quickAlertGroup : '';
        if (!studentName) {
          dom.quickAlertStudent.focus();
          showToast('Escribe el nombre del alumno/a');
          return;
        }
        if (!courseBase) {
          dom.quickAlertCourse.focus();
          showToast('Selecciona el aula de destino');
          return;
        }
        const courseFull = group ? `${courseBase} ${group}` : courseBase;
        dom.btnSendQuickAlert.disabled = true;
        try {
          const res = await window.AulyaClassroomAlerts.sendAlert({
            channelId: ensureClassroomChannelId(),
            studentFullName: studentName,
            course: courseFull,
            source: 'rapido',
            destination: state.quickAlertDestination || 'Secretaría / Conserjería'
          });
          dom.quickAlertStudent.value = '';
          if (dom.quickAlertMaskedPreview) dom.quickAlertMaskedPreview.hidden = true;
          const shortName = res && res.alert ? res.alert.studentShort : studentName;
          if (res && res.ok) {
            showToast(`Aviso enviado a ${courseFull} (${shortName})`);
          } else if (res && res.code === 'permission-denied') {
            showToast('Aviso guardado en local · Activa firestore.rules para enviar a otras pantallas');
          } else {
            showToast(`Aviso enviado en modo local a ${courseFull}`);
          }
        } finally {
          dom.btnSendQuickAlert.disabled = false;
        }
      });
    }

    if (dom.btnCopyQuickSchoolLink) {
      dom.btnCopyQuickSchoolLink.addEventListener('click', copySchoolPickerUrl);
    }
    if (dom.btnCopySchoolPickerLink) {
      dom.btnCopySchoolPickerLink.addEventListener('click', copySchoolPickerUrl);
    }
    if (dom.btnOpenClassroomLinks) {
      dom.btnOpenClassroomLinks.addEventListener('click', openClassroomLinksModal);
    }
    if (dom.btnOpenLinksFromSettings) {
      dom.btnOpenLinksFromSettings.addEventListener('click', () => {
        closeSettingsModal();
        openClassroomLinksModal();
      });
    }
    if (dom.btnOpenRulesInSettings) {
      dom.btnOpenRulesInSettings.addEventListener('click', () => openSettingsModal(true));
    }
    if (dom.btnCloseClassroomLinks) {
      dom.btnCloseClassroomLinks.addEventListener('click', closeClassroomLinksModal);
    }
    if (dom.classroomLinksModal) {
      dom.classroomLinksModal.addEventListener('click', (e) => {
        if (e.target === dom.classroomLinksModal) closeClassroomLinksModal();
      });
    }
    if (dom.btnCopyAllClassroomLinks) {
      dom.btnCopyAllClassroomLinks.addEventListener('click', async () => {
        if (!window.AulyaClassroomAlerts) return;
        const api = window.AulyaClassroomAlerts;
        const channelId = ensureClassroomChannelId();
        const schoolName = (!state.settings.schoolName || state.settings.schoolName === 'Control Escolar')
          ? 'Aulya Pass'
          : state.settings.schoolName;
        const classrooms = getAllConfiguredClassrooms();
        const lines = [
          `Enlaces de Pantalla de Aula · ${schoolName} (Aulya Pass)`,
          'Abrir en el PC EducaAndOS (fijar pestaña) o panel Android (Añadir a pantalla de inicio):',
          '',
          ...classrooms.map((c) => `${c}: ${api.buildClassroomUrl({ channelId, course: c, schoolName })}`)
        ].join('\n');
        try {
          await navigator.clipboard.writeText(lines);
          showToast(`Copiados los ${classrooms.length} enlaces de aulas`);
        } catch {
          prompt('Copia la lista de enlaces:', lines);
        }
      });
    }
    if (dom.btnPrintClassroomQrs) {
      dom.btnPrintClassroomQrs.addEventListener('click', () => {
        document.body.classList.add('printing-classroom-qrs');
        window.print();
      });
      window.addEventListener('afterprint', () => {
        document.body.classList.remove('printing-classroom-qrs');
      });
    }

    // Settings Classroom Alerts toggles & channel management
    if (dom.toggleClassroomAlertsEnabled) {
      dom.toggleClassroomAlertsEnabled.addEventListener('change', () => {
        state.settings.classroomAlertsEnabled = dom.toggleClassroomAlertsEnabled.checked;
        saveSettings();
        updateSalidaAlertStripUI();
        showToast(state.settings.classroomAlertsEnabled ? 'Avisos automáticos al aula activados' : 'Avisos automáticos al aula desactivados');
      });
    }
    if (dom.btnRegenerateChannel) {
      dom.btnRegenerateChannel.addEventListener('click', () => {
        if (!window.AulyaClassroomAlerts) return;
        if (!confirm('¿Generar un nuevo canal privado de avisos? Las pantallas de aula actuales dejarán de recibir avisos hasta que abran los nuevos enlaces.')) return;
        state.settings.classroomChannelId = window.AulyaClassroomAlerts.generateChannelId();
        saveSettings();
        if (dom.inputClassroomChannel) dom.inputClassroomChannel.value = state.settings.classroomChannelId;
        startClassroomAlertsSync();
        renderClassroomsPresenceGrid();
        showToast('Nuevo canal privado de aulas generado');
      });
    }
    if (dom.btnCopyFirestoreRules) {
      dom.btnCopyFirestoreRules.addEventListener('click', async () => {
        await loadFirestoreRulesPreview();
        try {
          await navigator.clipboard.writeText(state.firestoreRulesText || '');
          showToast('Reglas firestore.rules copiadas al portapapeles');
        } catch {
          showToast('Selecciona y copia el bloque de reglas manualmente');
        }
      });
    }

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
    dom.btnOpenDriveSettings.addEventListener('click', () => openSettingsModal(false));
    dom.btnOpenSettings.addEventListener('click', () => openSettingsModal(false));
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
        else if (dom.classroomLinksModal && !dom.classroomLinksModal.hidden) closeClassroomLinksModal();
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

    if (dom.btnToggleDriveSecret && dom.inputDriveSecret) {
      dom.btnToggleDriveSecret.addEventListener('click', () => {
        const showing = dom.inputDriveSecret.type === 'text';
        dom.inputDriveSecret.type = showing ? 'password' : 'text';
        dom.btnToggleDriveSecret.textContent = showing ? 'Ver' : 'Ocultar';
      });
    }

    if (dom.btnGenerateDriveSecret && dom.inputDriveSecret) {
      dom.btnGenerateDriveSecret.addEventListener('click', () => {
        const hadConnected = Boolean(state.settings.scriptUrl.trim() && state.settings.driveSecret);
        if (hadConnected && !confirm('¿Generar una nueva clave secreta? Tendrás que actualizar API_SECRET en Apps Script y desplegar una nueva versión.')) {
          return;
        }
        const fresh = generateDriveSecret();
        state.settings.driveSecret = fresh;
        dom.inputDriveSecret.value = fresh;
        dom.inputDriveSecret.type = 'text';
        if (dom.btnToggleDriveSecret) dom.btnToggleDriveSecret.textContent = 'Ocultar';
        saveSettings();
        refreshSettingsDriveSnippetUI();
        showToast('Nueva clave secreta generada · Code.gs actualizado');
      });
    }

    if (dom.inputDriveSecret) {
      dom.inputDriveSecret.addEventListener('input', () => {
        state.settings.driveSecret = dom.inputDriveSecret.value.trim();
        refreshSettingsDriveSnippetUI();
      });
    }

    dom.btnSaveAndTestDrive.addEventListener('click', () => {
      if (requirePassLicense('Conectar el Google Drive del colegio está disponible con la licencia de tu centro.')) saveAndTestDriveConnection();
    });
    dom.btnSyncPending.addEventListener('click', () => syncWithDrive(true));
    dom.btnDisconnectDrive.addEventListener('click', () => {
      state.settings.scriptUrl = '';
      state.settings.driveSecret = '';
      dom.inputScriptUrl.value = '';
      if (dom.inputDriveSecret) dom.inputDriveSecret.value = '';
      saveSettings();
      refreshSettingsDriveSnippetUI();
      updateDriveStatusUI();
      dom.driveConnectionMsg.textContent = 'Desconectado de Google Drive. Guardado en modo local.';
      showToast('Google Drive desconectado');
    });

    dom.btnCopyAppsScript.addEventListener('click', async () => {
      ensureDriveSecret();
      refreshSettingsDriveSnippetUI();
      try {
        await navigator.clipboard.writeText(buildAppsScriptCode());
        showToast('Código Code.gs copiado (con clave secreta incluida)');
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
    ensureClassroomChannelId();
    renderCourseAndGroupControls();
    bindEvents();
    initSignaturePad();
    updateClock();
    setInterval(updateClock, 1000);
    applyDatePreset('today');
    renderAll();
    startClassroomAlertsSync();

    if (isDriveConnected()) {
      syncWithDrive(false);
    }
  }

  if (window.AulyaLicense) window.AulyaLicense.onChange(() => renderAll());
  init();
})();
