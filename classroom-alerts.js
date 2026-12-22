/* ==========================================================================
   Aulya Pass · Motor de Avisos a Aulas en Tiempo Real (Firebase Firestore)
   Privacidad RGPD: solo transmite nombre e iniciales de apellidos (Mateo F. L.)
   y borra automáticamente los avisos de días anteriores.
   © 2026 Rafael Sánchez Guzmán. Todos los derechos reservados.
   ========================================================================== */
(function (global) {
  'use strict';

  const FIRESTORE_SDK_VERSION = '10.14.1';
  const PRESENCE_STALE_MS = 125000; // 2 min 5 s (heartbeat cada 45 s)
  const CHANNEL_REGEX = /^ap_[a-z0-9]{24,48}$/;
  const DEVICE_ID_STORAGE_KEY = 'aulya_pass_device_id_v1';
  const PURGE_DATE_PREFIX = 'aulya_pass_last_purge_';

  // Nombres compuestos muy frecuentes en España para conservar el nombre completo
  // y convertir únicamente los apellidos a iniciales.
  const COMPOUND_SECOND_NAMES = new Set([
    'maria', 'maría', 'jose', 'josé', 'luis', 'carlos', 'manuel', 'antonio',
    'angel', 'ángel', 'miguel', 'javier', 'jesus', 'jesús', 'francisco',
    'pedro', 'juan', 'david', 'daniel', 'alejandro', 'pablo', 'alberto',
    'enrique', 'ramon', 'ramón', 'ignacio', 'fernando', 'rafael', 'andres', 'andrés',
    'carmen', 'isabel', 'teresa', 'luisa', 'dolores', 'pilar', 'rosa',
    'victoria', 'eugenia', 'elena', 'belen', 'belén', 'nieves', 'rocio', 'rocío',
    'mar', 'paz', 'luz', 'sol', 'cruz', 'valle', 'angeles', 'ángeles',
    'auxiliadora', 'consuelo', 'mercedes', 'esperanza', 'milagros', 'soledad',
    'asuncion', 'asunción', 'concepcion', 'concepción', 'inmaculada', 'cristina',
    'laura', 'paula', 'sofia', 'sofía', 'lucia', 'lucía', 'ana', 'alba', 'julia',
    'clara', 'sara', 'eva', 'irene', 'marta', 'noelia', 'patricia', 'raquel'
  ]);

  const COMPOUND_FIRST_NAMES = new Set([
    'maria', 'maría', 'jose', 'josé', 'juan', 'ana', 'luis', 'miguel',
    'francisco', 'pedro', 'antonio', 'carlos', 'angel', 'ángel', 'jesus',
    'jesús', 'manuel', 'david', 'rosa', 'carmen', 'eva', 'marta', 'sara',
    'alba', 'clara', 'paula', 'elena', 'julia', 'laura', 'sofia', 'sofía',
    'pablo', 'victor', 'víctor', 'jorge', 'sergio', 'alvaro', 'álvaro',
    'alejandro', 'daniel', 'rafael', 'fernando', 'javier'
  ]);

  const SURNAME_PARTICLES = new Set([
    'de', 'del', 'la', 'las', 'los', 'el', 'y', 'i', 'da', 'do', 'dos', 'das', 'van', 'von'
  ]);

  function normalizeText(str) {
    return String(str || '')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toLowerCase()
      .trim();
  }

  function capitalizeWord(word) {
    if (!word) return '';
    return word.charAt(0).toUpperCase() + word.slice(1);
  }

  /**
   * Convierte un nombre completo en "Nombre + iniciales de apellidos" para RGPD.
   * Ejemplos:
   * - "Mateo Fernández López"         -> "Mateo F. L."
   * - "María del Carmen García Ruiz"  -> "María del Carmen G. R."
   * - "José Luis de la Torre Sánchez" -> "José Luis T. S."
   * - "Lucía Gómez"                   -> "Lucía G."
   * - "Mateo F. L."                   -> "Mateo F. L."
   */
  function maskStudentName(fullName) {
    const clean = String(fullName || '').replace(/\s+/g, ' ').trim();
    if (!clean) return '';

    const tokens = clean.split(' ').filter(Boolean);
    if (tokens.length === 1) {
      return tokens[0].slice(0, 50);
    }

    // Determinar cuántos tokens pertenecen al nombre de pila
    let firstCount = 1;
    const t0 = normalizeText(tokens[0]);
    const t1 = normalizeText(tokens[1] || '');
    const t2 = normalizeText(tokens[2] || '');

    // Caso "María del Carmen ..." / "María de los Ángeles ..." / "María de la Cruz ..."
    if ((t0 === 'maria' || t0 === 'maría') && t1 === 'del' && tokens.length >= 4 && COMPOUND_SECOND_NAMES.has(t2)) {
      firstCount = 3;
    } else if ((t0 === 'maria' || t0 === 'maría') && t1 === 'de' && (t2 === 'la' || t2 === 'los' || t2 === 'las') && tokens.length >= 5) {
      firstCount = 4;
    } else if (tokens.length >= 3 && COMPOUND_FIRST_NAMES.has(t0) && COMPOUND_SECOND_NAMES.has(t1)) {
      // Caso "José Luis García Pérez" / "Ana María López Ruiz" (requiere al menos 1 apellido detrás)
      // Evita tratar una inicial ya abreviada ("F.") como segundo nombre
      if (!/^[a-zA-ZÁÉÍÓÚÜÑáéíóúüñ]\.$/.test(tokens[1])) {
        firstCount = 2;
      }
    }

    const firstName = tokens.slice(0, firstCount).join(' ');
    const surnameTokens = tokens.slice(firstCount);
    const initials = [];

    for (const rawTok of surnameTokens) {
      const stripped = rawTok.replace(/\.+$/g, '');
      if (!stripped) continue;
      if (SURNAME_PARTICLES.has(normalizeText(stripped))) continue;
      const letter = stripped.charAt(0).toUpperCase();
      if (letter) initials.push(`${letter}.`);
    }

    if (initials.length === 0) {
      return firstName.slice(0, 50);
    }

    return `${firstName} ${initials.join(' ')}`.slice(0, 50);
  }

  function slugifyCourse(course) {
    const slug = normalizeText(course)
      .replace(/[ºª.]/g, '')
      .replace(/[^a-z0-9]+/g, '-')
      .replace(/^-+|-+$/g, '')
      .slice(0, 48);
    return slug || 'aula';
  }

  function randomChars(length) {
    const alphabet = 'abcdefghijklmnopqrstuvwxyz0123456789';
    const bytes = new Uint8Array(length);
    if (global.crypto && typeof global.crypto.getRandomValues === 'function') {
      global.crypto.getRandomValues(bytes);
    } else {
      for (let i = 0; i < length; i++) {
        bytes[i] = Math.floor(Math.random() * 256);
      }
    }
    let out = '';
    for (let i = 0; i < length; i++) {
      out += alphabet[bytes[i] % alphabet.length];
    }
    return out;
  }

  function generateChannelId() {
    return 'ap_' + randomChars(28);
  }

  function isValidChannelId(id) {
    return typeof id === 'string' && CHANNEL_REGEX.test(id.trim());
  }

  function generateAlertId() {
    return 'al_' + Date.now().toString(36) + '_' + randomChars(10);
  }

  function getOrCreateDeviceId() {
    try {
      const existing = localStorage.getItem(DEVICE_ID_STORAGE_KEY);
      if (existing && /^[a-zA-Z0-9_-]{8,36}$/.test(existing)) return existing;
      const created = 'dev_' + randomChars(12);
      localStorage.setItem(DEVICE_ID_STORAGE_KEY, created);
      return created;
    } catch {
      return 'dev_' + randomChars(12);
    }
  }

  function detectDeviceType() {
    const ua = String(navigator.userAgent || '');
    if (/Android/i.test(ua)) return 'android';
    if (/iPad|Macintosh/i.test(ua) && navigator.maxTouchPoints > 1) return 'tablet';
    if (/Linux|X11|Windows|Macintosh/i.test(ua)) return 'pc';
    return 'web';
  }

  function getDeviceTypeLabel(type) {
    switch (type) {
      case 'android': return 'Panel Android';
      case 'pc': return 'PC EducaAndOS';
      case 'tablet': return 'Tablet';
      default: return 'Navegador';
    }
  }

  function toLocalISODate(date = new Date()) {
    const y = date.getFullYear();
    const m = String(date.getMonth() + 1).padStart(2, '0');
    const d = String(date.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }

  function toLocalHHMM(date = new Date()) {
    const hh = String(date.getHours()).padStart(2, '0');
    const mm = String(date.getMinutes()).padStart(2, '0');
    return `${hh}:${mm}`;
  }

  function getEndOfDayDate(now = new Date()) {
    return new Date(now.getFullYear(), now.getMonth(), now.getDate(), 23, 59, 59, 999);
  }

  // ========================================================================
  // URL Helpers para enlaces directos de aula (usa #hash por privacidad)
  // ========================================================================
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
      label: 'ESO',
      courses: ['1.º ESO', '2.º ESO', '3.º ESO', '4.º ESO']
    },
    bachillerato: {
      label: 'Bachillerato',
      courses: ['1.º Bachillerato', '2.º Bachillerato']
    }
  };

  function normalizeStagesList(stages) {
    const arr = Array.isArray(stages)
      ? stages
      : String(stages || '').split(',').map((s) => s.trim()).filter(Boolean);
    const valid = arr.filter((s) => Boolean(STAGE_COURSES[s]));
    return valid.length > 0 ? valid : ['infantil', 'primaria'];
  }

  function normalizeLinesCount(lines) {
    const n = Number(lines);
    return [1, 2, 3, 4].includes(n) ? n : 2;
  }

  function getGroupedClassrooms(stages, lines) {
    const validStages = normalizeStagesList(stages);
    const lineCount = normalizeLinesCount(lines);
    const groups = lineCount === 1 ? [] : ['A', 'B', 'C', 'D'].slice(0, lineCount);
    return ['infantil', 'primaria', 'eso', 'bachillerato']
      .filter((key) => validStages.includes(key))
      .map((key) => {
        const cfg = STAGE_COURSES[key];
        const items = [];
        for (const c of cfg.courses) {
          if (groups.length === 0) items.push(c);
          else groups.forEach((g) => items.push(`${c} ${g}`));
        }
        return { key, label: cfg.label, classrooms: items };
      });
  }

  function getBaseAulaHref() {
    return (global.location && global.location.origin && global.location.origin !== 'null')
      ? new URL('./aula.html', global.location.href).href
      : 'https://pass.aulya.es/aula.html';
  }

  function buildClassroomUrl({ channelId, course, schoolName, stages, lines }) {
    const params = new URLSearchParams();
    params.set('ch', String(channelId || '').trim());
    params.set('c', String(course || '').trim());
    if (schoolName && String(schoolName).trim()) {
      params.set('s', String(schoolName).trim());
    }
    if (stages) {
      params.set('st', normalizeStagesList(stages).join(','));
    }
    if (lines) {
      params.set('l', String(normalizeLinesCount(lines)));
    }
    return `${getBaseAulaHref()}#${params.toString()}`;
  }

  function buildSchoolPickerUrl({ channelId, schoolName, stages, lines }) {
    const params = new URLSearchParams();
    params.set('ch', String(channelId || '').trim());
    if (schoolName && String(schoolName).trim()) {
      params.set('s', String(schoolName).trim());
    }
    params.set('st', normalizeStagesList(stages).join(','));
    params.set('l', String(normalizeLinesCount(lines)));
    return `${getBaseAulaHref()}#${params.toString()}`;
  }

  function parseClassroomHash(rawHash) {
    const clean = String(rawHash || '').replace(/^#/, '');
    if (!clean) return null;
    try {
      const params = new URLSearchParams(clean);
      const channelId = (params.get('ch') || '').trim();
      const course = (params.get('c') || '').trim();
      const schoolName = (params.get('s') || '').trim();
      const stagesRaw = (params.get('st') || '').trim();
      const linesRaw = (params.get('l') || '').trim();
      if (!channelId && !course) return null;
      return {
        channelId,
        course,
        schoolName,
        stages: stagesRaw ? normalizeStagesList(stagesRaw) : ['infantil', 'primaria'],
        lines: linesRaw ? normalizeLinesCount(linesRaw) : 2
      };
    } catch {
      return null;
    }
  }

  // ========================================================================
  // Web Audio API: Timbre escolar suave (sin archivos MP3 externos)
  // ========================================================================
  let audioCtx = null;

  function unlockAudio() {
    const AudioCtx = global.AudioContext || global.webkitAudioContext;
    if (!AudioCtx) return false;
    try {
      if (!audioCtx) audioCtx = new AudioCtx();
      if (audioCtx.state === 'suspended') {
        audioCtx.resume().catch(() => {});
      }
      return true;
    } catch {
      return false;
    }
  }

  function playClassroomChime(kind = 'alert') {
    const AudioCtx = global.AudioContext || global.webkitAudioContext;
    if (!AudioCtx) return false;
    try {
      if (!audioCtx) audioCtx = new AudioCtx();
      if (audioCtx.state === 'suspended') {
        audioCtx.resume().catch(() => {});
      }
      const now = audioCtx.currentTime + 0.02;

      // Secuencia musical cálida estilo campana/marimba escolar (respetuosa en clase)
      const notes = kind === 'ack'
        ? [
            { freq: 523.25, start: 0, dur: 0.22, gain: 0.14 },     // C5
            { freq: 659.25, start: 0.12, dur: 0.35, gain: 0.16 }   // E5
          ]
        : [
            { freq: 523.25, start: 0, dur: 0.45, gain: 0.22 },     // C5
            { freq: 659.25, start: 0.18, dur: 0.48, gain: 0.22 },  // E5
            { freq: 783.99, start: 0.36, dur: 0.72, gain: 0.25 }   // G5
          ];

      for (const n of notes) {
        const osc = audioCtx.createOscillator();
        const overtone = audioCtx.createOscillator();
        const gainNode = audioCtx.createGain();
        const overtoneGain = audioCtx.createGain();

        osc.type = 'sine';
        osc.frequency.setValueAtTime(n.freq, now + n.start);

        overtone.type = 'triangle';
        overtone.frequency.setValueAtTime(n.freq * 2, now + n.start);

        gainNode.gain.setValueAtTime(0.0001, now + n.start);
        gainNode.gain.exponentialRampToValueAtTime(n.gain, now + n.start + 0.02);
        gainNode.gain.exponentialRampToValueAtTime(0.0001, now + n.start + n.dur);

        overtoneGain.gain.setValueAtTime(0.0001, now + n.start);
        overtoneGain.gain.exponentialRampToValueAtTime(n.gain * 0.16, now + n.start + 0.015);
        overtoneGain.gain.exponentialRampToValueAtTime(0.0001, now + n.start + n.dur * 0.65);

        osc.connect(gainNode);
        overtone.connect(overtoneGain);
        gainNode.connect(audioCtx.destination);
        overtoneGain.connect(audioCtx.destination);

        osc.start(now + n.start);
        overtone.start(now + n.start);
        osc.stop(now + n.start + n.dur + 0.05);
        overtone.stop(now + n.start + n.dur + 0.05);
      }
      return true;
    } catch {
      return false;
    }
  }

  // ========================================================================
  // Carga perezosa de Firebase Firestore SDK v10 compat
  // ========================================================================
  let firestoreInstance = null;
  let firestoreLoadPromise = null;

  function getFirebaseConfig() {
    const cfg = global.AULYA_LICENSE_CONFIG && global.AULYA_LICENSE_CONFIG.firebaseConfig;
    if (cfg && cfg.apiKey && cfg.projectId) return cfg;
    return null;
  }

  function loadScriptOnce(src) {
    return new Promise((resolve, reject) => {
      const existing = document.querySelector(`script[src="${src}"]`);
      if (existing) {
        if (existing.dataset.loaded === '1') {
          resolve();
          return;
        }
        existing.addEventListener('load', () => resolve(), { once: true });
        existing.addEventListener('error', () => reject(new Error(`Error cargando ${src}`)), { once: true });
        return;
      }
      const s = document.createElement('script');
      s.src = src;
      s.async = true;
      s.onload = () => {
        s.dataset.loaded = '1';
        resolve();
      };
      s.onerror = () => reject(new Error(`No se pudo cargar ${src}`));
      document.head.appendChild(s);
    });
  }

  function ensureFirestore() {
    if (firestoreInstance) return Promise.resolve(firestoreInstance);
    const fc = getFirebaseConfig();
    if (!fc) {
      return Promise.reject(new Error('Falta firebaseConfig en aulya-license-config.js'));
    }
    if (firestoreLoadPromise) return firestoreLoadPromise;

    const appUrl = `https://www.gstatic.com/firebasejs/${FIRESTORE_SDK_VERSION}/firebase-app-compat.js`;
    const fsUrl = `https://www.gstatic.com/firebasejs/${FIRESTORE_SDK_VERSION}/firebase-firestore-compat.js`;

    const loadApp = (global.firebase && typeof global.firebase.initializeApp === 'function')
      ? Promise.resolve()
      : loadScriptOnce(appUrl);

    firestoreLoadPromise = loadApp
      .then(() => {
        if (global.firebase && typeof global.firebase.firestore === 'function') return;
        return loadScriptOnce(fsUrl);
      })
      .then(() => {
        const fb = global.firebase;
        const app = fb.apps && fb.apps.length ? fb.app() : fb.initializeApp(fc);
        firestoreInstance = app.firestore();
        return firestoreInstance;
      })
      .catch((err) => {
        firestoreLoadPromise = null;
        throw err;
      });

    return firestoreLoadPromise;
  }

  // ========================================================================
  // Espejo local con BroadcastChannel + suscriptores en la misma pestaña
  // ========================================================================
  const localChannels = new Map();
  const localAlertsStore = new Map();      // channelId -> Map(alertId -> alert)
  const localPresenceStore = new Map();    // channelId -> Map(presenceId -> presence)
  const localAlertSubscribers = new Map(); // channelId -> Set<fn>
  const localPresenceSubscribers = new Map(); // channelId -> Set<fn>

  function withTimeout(promise, ms = 4500) {
    let timer = null;
    return Promise.race([
      promise,
      new Promise((_, reject) => {
        timer = setTimeout(() => {
          const err = new Error('Tiempo de espera agotado al sincronizar con Firestore');
          err.code = 'timeout';
          reject(err);
        }, ms);
      })
    ]).finally(() => {
      if (timer) clearTimeout(timer);
    });
  }

  function alertFreshnessScore(a) {
    if (!a) return 0;
    const statusWeight = a.status === 'acknowledged' || a.status === 'cancelled' ? 2 : 1;
    const ts = Math.max(
      Number(a.acknowledgedAtMs || 0),
      Number(a.cancelledAtMs || 0),
      Number(a.remindedAtMs || 0),
      Number(a.createdAtMs || 0)
    );
    return statusWeight * 1e15 + ts;
  }

  function pickFresherAlert(a, b) {
    if (!a) return b;
    if (!b) return a;
    return alertFreshnessScore(b) >= alertFreshnessScore(a) ? b : a;
  }

  function getBroadcastChannel(channelId) {
    if (typeof BroadcastChannel === 'undefined') return null;
    if (!localChannels.has(channelId)) {
      localChannels.set(channelId, new BroadcastChannel(`aulya_pass_alerts_${channelId}`));
    }
    return localChannels.get(channelId);
  }

  function postLocalBroadcast(channelId, payload) {
    try {
      const bc = getBroadcastChannel(channelId);
      if (bc) bc.postMessage(payload);
    } catch {}
  }

  function notifyLocalAlertSubscribers(channelId) {
    const subs = localAlertSubscribers.get(channelId);
    if (!subs) return;
    subs.forEach((fn) => {
      try { fn(); } catch {}
    });
  }

  function notifyLocalPresenceSubscribers(channelId) {
    const subs = localPresenceSubscribers.get(channelId);
    if (!subs) return;
    subs.forEach((fn) => {
      try { fn(); } catch {}
    });
  }

  function putLocalAlert(channelId, alert, notify = true) {
    if (!alert || !alert.id) return;
    if (!localAlertsStore.has(channelId)) localAlertsStore.set(channelId, new Map());
    const map = localAlertsStore.get(channelId);
    const merged = pickFresherAlert(map.get(alert.id), alert);
    map.set(alert.id, merged);
    if (notify) notifyLocalAlertSubscribers(channelId);
  }

  function putLocalPresence(channelId, presenceId, data, notify = true) {
    if (!localPresenceStore.has(channelId)) localPresenceStore.set(channelId, new Map());
    localPresenceStore.get(channelId).set(presenceId, data);
    if (notify) notifyLocalPresenceSubscribers(channelId);
  }

  // ========================================================================
  // Operaciones de Avisos (Firestore + BroadcastChannel espejo inmediato)
  // ========================================================================
  async function sendAlert({
    channelId,
    studentFullName,
    course,
    source = 'salida',
    destination = 'Secretaría / Conserjería',
    recordId = ''
  }) {
    if (!isValidChannelId(channelId)) {
      throw new Error('Canal de avisos no válido.');
    }
    const studentShort = maskStudentName(studentFullName);
    if (!studentShort) {
      throw new Error('Introduce el nombre del alumno/a.');
    }
    const cleanCourse = String(course || '').trim().slice(0, 48);
    if (!cleanCourse) {
      throw new Error('Selecciona el curso del aula.');
    }

    const now = new Date();
    const alertId = generateAlertId();
    const courseSlug = slugifyCourse(cleanCourse);
    const cleanSource = source === 'rapido' ? 'rapido' : 'salida';
    const cleanDest = String(destination || 'Secretaría / Conserjería').trim().slice(0, 48) || 'Secretaría / Conserjería';
    const cleanRecordId = String(recordId || '').trim().slice(0, 48);
    const endOfDay = getEndOfDayDate(now);

    const alertData = {
      studentShort,
      course: cleanCourse,
      courseSlug,
      date: toLocalISODate(now),
      time: toLocalHHMM(now),
      status: 'pending',
      source: cleanSource,
      destination: cleanDest,
      createdAtMs: now.getTime(),
      recordId: cleanRecordId
    };

    const localAlert = { id: alertId, ...alertData };
    putLocalAlert(channelId, localAlert, true);
    postLocalBroadcast(channelId, { kind: 'alert_upsert', alert: localAlert });

    try {
      const db = await withTimeout(ensureFirestore(), 4500);
      const expiresAt = global.firebase.firestore.Timestamp.fromDate(endOfDay);
      await withTimeout(
        db
          .collection('pass_channels')
          .doc(channelId)
          .collection('alerts')
          .doc(alertId)
          .set({
            ...alertData,
            expiresAt
          }),
        4500
      );
      return { ok: true, transport: 'firestore', alert: localAlert };
    } catch (err) {
      const code = (err && err.code) || 'error';
      return { ok: false, transport: 'local', code, error: err, alert: localAlert };
    }
  }

  async function acknowledgeAlert({ channelId, alertId, acknowledgedBy = '' }) {
    if (!isValidChannelId(channelId) || !alertId) return { ok: false };
    const now = new Date();
    const patch = {
      status: 'acknowledged',
      acknowledgedAtMs: now.getTime(),
      acknowledgedTime: toLocalHHMM(now),
      acknowledgedBy: String(acknowledgedBy || '').trim().slice(0, 40)
    };

    const existing = localAlertsStore.get(channelId)?.get(alertId);
    if (existing) {
      const updated = { ...existing, ...patch };
      putLocalAlert(channelId, updated, true);
      postLocalBroadcast(channelId, { kind: 'alert_upsert', alert: updated });
    } else {
      postLocalBroadcast(channelId, { kind: 'alert_patch', alertId, patch });
      notifyLocalAlertSubscribers(channelId);
    }

    try {
      const db = await withTimeout(ensureFirestore(), 4500);
      await withTimeout(
        db
          .collection('pass_channels')
          .doc(channelId)
          .collection('alerts')
          .doc(alertId)
          .update(patch),
        4500
      );
      return { ok: true };
    } catch (err) {
      return { ok: false, code: (err && err.code) || 'error', error: err };
    }
  }

  async function cancelAlert({ channelId, alertId }) {
    if (!isValidChannelId(channelId) || !alertId) return { ok: false };
    const patch = {
      status: 'cancelled',
      cancelledAtMs: Date.now()
    };

    const existing = localAlertsStore.get(channelId)?.get(alertId);
    if (existing) {
      const updated = { ...existing, ...patch };
      putLocalAlert(channelId, updated, true);
      postLocalBroadcast(channelId, { kind: 'alert_upsert', alert: updated });
    } else {
      postLocalBroadcast(channelId, { kind: 'alert_patch', alertId, patch });
      notifyLocalAlertSubscribers(channelId);
    }

    try {
      const db = await withTimeout(ensureFirestore(), 4500);
      await withTimeout(
        db
          .collection('pass_channels')
          .doc(channelId)
          .collection('alerts')
          .doc(alertId)
          .update(patch),
        4500
      );
      return { ok: true };
    } catch (err) {
      return { ok: false, code: (err && err.code) || 'error', error: err };
    }
  }

  async function remindAlert({ channelId, alertId, currentRemindCount = 0 }) {
    if (!isValidChannelId(channelId) || !alertId) return { ok: false };
    const nextCount = Math.min(10, Math.max(1, Number(currentRemindCount || 0) + 1));
    const patch = {
      status: 'pending',
      remindedAtMs: Date.now(),
      remindCount: nextCount
    };

    const existing = localAlertsStore.get(channelId)?.get(alertId);
    if (existing) {
      const updated = { ...existing, ...patch };
      putLocalAlert(channelId, updated, true);
      postLocalBroadcast(channelId, { kind: 'alert_upsert', alert: updated });
    } else {
      postLocalBroadcast(channelId, { kind: 'alert_patch', alertId, patch });
      notifyLocalAlertSubscribers(channelId);
    }

    try {
      const db = await withTimeout(ensureFirestore(), 4500);
      await withTimeout(
        db
          .collection('pass_channels')
          .doc(channelId)
          .collection('alerts')
          .doc(alertId)
          .update(patch),
        4500
      );
      return { ok: true };
    } catch (err) {
      return { ok: false, code: (err && err.code) || 'error', error: err };
    }
  }

  // ========================================================================
  // Presencia de Aulas (indicador 🟢 / ⚪ en tiempo real)
  // ========================================================================
  async function upsertClassroomPresence({ channelId, course, deviceId, deviceType, online = true }) {
    if (!isValidChannelId(channelId) || !course) return { ok: false };
    const cleanCourse = String(course).trim().slice(0, 48);
    const courseSlug = slugifyCourse(cleanCourse);
    const cleanDeviceId = String(deviceId || getOrCreateDeviceId()).replace(/[^a-zA-Z0-9_-]/g, '').slice(0, 36);
    const cleanType = ['pc', 'android', 'tablet', 'web'].includes(deviceType) ? deviceType : detectDeviceType();
    const now = new Date();
    const presenceId = `${courseSlug}__${cleanDeviceId}`.toLowerCase().slice(0, 80);

    const payload = {
      course: cleanCourse,
      courseSlug,
      deviceId: cleanDeviceId,
      deviceType: cleanType,
      date: toLocalISODate(now),
      online: Boolean(online),
      lastSeenMs: now.getTime()
    };

    putLocalPresence(channelId, presenceId, { id: presenceId, ...payload }, true);
    postLocalBroadcast(channelId, { kind: 'presence_upsert', presenceId, data: { id: presenceId, ...payload } });

    try {
      const db = await withTimeout(ensureFirestore(), 4500);
      const expiresAt = global.firebase.firestore.Timestamp.fromDate(getEndOfDayDate(now));
      await withTimeout(
        db
          .collection('pass_channels')
          .doc(channelId)
          .collection('presence')
          .doc(presenceId)
          .set({
            ...payload,
            expiresAt
          }),
        4500
      );
      return { ok: true };
    } catch (err) {
      return { ok: false, code: (err && err.code) || 'error', error: err };
    }
  }

  /**
   * Agrupa documentos de presencia por `courseSlug` y filtra los activos recientes.
   * Devuelve Map<courseSlug, { online: boolean, devices: Array }>
   */
  function computeOnlineMap(presenceDocs, nowMs = Date.now()) {
    const map = new Map();
    for (const doc of presenceDocs || []) {
      if (!doc || !doc.courseSlug) continue;
      const fresh = doc.online === true && Number(doc.lastSeenMs || 0) >= (nowMs - PRESENCE_STALE_MS);
      if (!fresh) continue;
      const entry = map.get(doc.courseSlug) || { online: true, devices: [] };
      entry.devices.push(doc);
      map.set(doc.courseSlug, entry);
    }
    return map;
  }

  // ========================================================================
  // Suscripciones en tiempo real (Firestore + BroadcastChannel espejo)
  // ========================================================================
  function subscribeSchoolAlerts(channelId, todayIso, onUpdate, onStatus) {
    if (!isValidChannelId(channelId)) {
      if (onStatus) onStatus('invalid');
      return () => {};
    }

    let closed = false;
    let unsubFs = null;
    let seenServerSnap = false;
    const remoteMap = new Map();

    const emit = () => {
      if (closed) return;
      const merged = new Map();
      const localMap = localAlertsStore.get(channelId);
      if (localMap) {
        for (const [k, v] of localMap.entries()) {
          if (v && v.date === todayIso) merged.set(k, v);
        }
      }
      for (const [k, v] of remoteMap.entries()) {
        if (v && v.date === todayIso) {
          merged.set(k, pickFresherAlert(merged.get(k), v));
        }
      }
      const list = Array.from(merged.values()).sort((a, b) => (b.createdAtMs || 0) - (a.createdAtMs || 0));
      onUpdate(list);
    };

    if (!localAlertSubscribers.has(channelId)) localAlertSubscribers.set(channelId, new Set());
    localAlertSubscribers.get(channelId).add(emit);

    const bc = getBroadcastChannel(channelId);
    const onBcMessage = (ev) => {
      const msg = ev && ev.data;
      if (!msg) return;
      if (msg.kind === 'alert_upsert' && msg.alert) {
        putLocalAlert(channelId, msg.alert, true);
      } else if (msg.kind === 'alert_patch' && msg.alertId && msg.patch) {
        const prev = remoteMap.get(msg.alertId) || localAlertsStore.get(channelId)?.get(msg.alertId);
        if (prev) {
          putLocalAlert(channelId, { ...prev, ...msg.patch }, true);
        }
      } else if (msg.kind === 'sync_request') {
        // Responder a aulas recién abiertas en el mismo navegador con los avisos locales del día
        const localMap = localAlertsStore.get(channelId);
        if (localMap) {
          for (const a of localMap.values()) {
            if (a && a.date === todayIso) {
              postLocalBroadcast(channelId, { kind: 'alert_upsert', alert: a });
            }
          }
        }
      }
    };
    if (bc) bc.addEventListener('message', onBcMessage);

    if (onStatus) onStatus('connecting');
    ensureFirestore()
      .then((db) => {
        if (closed) return;
        unsubFs = db
          .collection('pass_channels')
          .doc(channelId)
          .collection('alerts')
          .where('date', '==', todayIso)
          .onSnapshot(
            (snap) => {
              remoteMap.clear();
              snap.forEach((doc) => {
                const item = { id: doc.id, ...doc.data() };
                remoteMap.set(doc.id, item);
                putLocalAlert(channelId, item, false);
              });
              const fromCache = Boolean(snap.metadata && snap.metadata.fromCache);
              if (!fromCache) {
                seenServerSnap = true;
                if (onStatus) onStatus('connected');
              } else if (!seenServerSnap && onStatus) {
                onStatus('local');
              }
              emit();
            },
            (err) => {
              const code = (err && err.code) || 'error';
              if (onStatus) onStatus(code === 'permission-denied' ? 'permission-denied' : 'error', err);
              emit();
            }
          );
      })
      .catch((err) => {
        if (onStatus) onStatus('error', err);
        emit();
      });

    emit();

    return () => {
      closed = true;
      localAlertSubscribers.get(channelId)?.delete(emit);
      if (typeof unsubFs === 'function') unsubFs();
      if (bc) bc.removeEventListener('message', onBcMessage);
    };
  }

  function subscribeClassroomAlerts(channelId, courseSlug, todayIso, onUpdate, onStatus) {
    if (!isValidChannelId(channelId) || !courseSlug) {
      if (onStatus) onStatus('invalid');
      return () => {};
    }

    let closed = false;
    let unsubFs = null;
    let seenServerSnap = false;
    const remoteMap = new Map();

    const emit = () => {
      if (closed) return;
      const merged = new Map();
      const localMap = localAlertsStore.get(channelId);
      if (localMap) {
        for (const [k, v] of localMap.entries()) {
          if (v && v.courseSlug === courseSlug && v.date === todayIso) merged.set(k, v);
        }
      }
      for (const [k, v] of remoteMap.entries()) {
        if (v && v.courseSlug === courseSlug && v.date === todayIso) {
          merged.set(k, pickFresherAlert(merged.get(k), v));
        }
      }
      const list = Array.from(merged.values()).sort((a, b) => (b.createdAtMs || 0) - (a.createdAtMs || 0));
      onUpdate(list);
    };

    if (!localAlertSubscribers.has(channelId)) localAlertSubscribers.set(channelId, new Set());
    localAlertSubscribers.get(channelId).add(emit);

    const bc = getBroadcastChannel(channelId);
    const onBcMessage = (ev) => {
      const msg = ev && ev.data;
      if (!msg) return;
      if (msg.kind === 'alert_upsert' && msg.alert && msg.alert.courseSlug === courseSlug) {
        putLocalAlert(channelId, msg.alert, true);
      } else if (msg.kind === 'alert_patch' && msg.alertId && msg.patch) {
        const prev = remoteMap.get(msg.alertId) || localAlertsStore.get(channelId)?.get(msg.alertId);
        if (prev) {
          putLocalAlert(channelId, { ...prev, ...msg.patch }, true);
        }
      }
    };
    if (bc) {
      bc.addEventListener('message', onBcMessage);
      postLocalBroadcast(channelId, { kind: 'sync_request', courseSlug });
    }

    if (onStatus) onStatus('connecting');
    ensureFirestore()
      .then((db) => {
        if (closed) return;
        // Consulta de un solo campo (cero índices compuestos necesarios)
        unsubFs = db
          .collection('pass_channels')
          .doc(channelId)
          .collection('alerts')
          .where('courseSlug', '==', courseSlug)
          .onSnapshot(
            (snap) => {
              remoteMap.clear();
              snap.forEach((doc) => {
                const data = doc.data();
                if (data && data.date === todayIso) {
                  const item = { id: doc.id, ...data };
                  remoteMap.set(doc.id, item);
                  putLocalAlert(channelId, item, false);
                }
              });
              const fromCache = Boolean(snap.metadata && snap.metadata.fromCache);
              if (!fromCache) {
                seenServerSnap = true;
                if (onStatus) onStatus('connected');
              } else if (!seenServerSnap && onStatus) {
                onStatus('local');
              }
              emit();
            },
            (err) => {
              const code = (err && err.code) || 'error';
              if (onStatus) onStatus(code === 'permission-denied' ? 'permission-denied' : 'error', err);
              emit();
            }
          );
      })
      .catch((err) => {
        if (onStatus) onStatus('error', err);
        emit();
      });

    emit();

    return () => {
      closed = true;
      localAlertSubscribers.get(channelId)?.delete(emit);
      if (typeof unsubFs === 'function') unsubFs();
      if (bc) bc.removeEventListener('message', onBcMessage);
    };
  }

  function subscribeSchoolPresence(channelId, todayIso, onUpdate, onStatus) {
    if (!isValidChannelId(channelId)) {
      if (onStatus) onStatus('invalid');
      return () => {};
    }

    let closed = false;
    let unsubFs = null;
    const remoteMap = new Map();

    const emit = () => {
      if (closed) return;
      const merged = new Map();
      const localMap = localPresenceStore.get(channelId);
      if (localMap) {
        for (const [k, v] of localMap.entries()) {
          if (v && v.date === todayIso) merged.set(k, v);
        }
      }
      for (const [k, v] of remoteMap.entries()) {
        if (v && v.date === todayIso) merged.set(k, v);
      }
      onUpdate(Array.from(merged.values()));
    };

    if (!localPresenceSubscribers.has(channelId)) localPresenceSubscribers.set(channelId, new Set());
    localPresenceSubscribers.get(channelId).add(emit);

    const bc = getBroadcastChannel(channelId);
    const onBcMessage = (ev) => {
      const msg = ev && ev.data;
      if (msg && msg.kind === 'presence_upsert' && msg.presenceId && msg.data) {
        putLocalPresence(channelId, msg.presenceId, msg.data, true);
      }
    };
    if (bc) bc.addEventListener('message', onBcMessage);

    ensureFirestore()
      .then((db) => {
        if (closed) return;
        unsubFs = db
          .collection('pass_channels')
          .doc(channelId)
          .collection('presence')
          .where('date', '==', todayIso)
          .onSnapshot(
            (snap) => {
              remoteMap.clear();
              snap.forEach((doc) => {
                remoteMap.set(doc.id, { id: doc.id, ...doc.data() });
              });
              if (onStatus && !(snap.metadata && snap.metadata.fromCache)) onStatus('connected');
              emit();
            },
            (err) => {
              const code = (err && err.code) || 'error';
              if (onStatus) onStatus(code === 'permission-denied' ? 'permission-denied' : 'error', err);
              emit();
            }
          );
      })
      .catch((err) => {
        if (onStatus) onStatus('error', err);
        emit();
      });

    emit();

    return () => {
      closed = true;
      localPresenceSubscribers.get(channelId)?.delete(emit);
      if (typeof unsubFs === 'function') unsubFs();
      if (bc) bc.removeEventListener('message', onBcMessage);
    };
  }

  // ========================================================================
  // Purga diaria automática (RGPD: borra avisos y presencias de días pasados)
  // ========================================================================
  async function purgeExpiredDailyData(channelId, todayIso = toLocalISODate()) {
    if (!isValidChannelId(channelId)) return { purged: 0 };
    const storageKey = `${PURGE_DATE_PREFIX}${channelId}`;
    try {
      if (localStorage.getItem(storageKey) === todayIso) {
        return { purged: 0, skipped: true };
      }
    } catch {}

    try {
      const db = await ensureFirestore();
      const channelRef = db.collection('pass_channels').doc(channelId);
      let purged = 0;

      for (const sub of ['alerts', 'presence']) {
        const snap = await channelRef.collection(sub).where('date', '<', todayIso).limit(200).get();
        if (!snap.empty) {
          const batch = db.batch();
          snap.forEach((doc) => {
            batch.delete(doc.ref);
            purged += 1;
          });
          await batch.commit();
        }
      }

      try { localStorage.setItem(storageKey, todayIso); } catch {}
      return { purged };
    } catch {
      return { purged: 0 };
    }
  }

  // ========================================================================
  // Exportación global
  // ========================================================================
  global.AulyaClassroomAlerts = {
    PRESENCE_STALE_MS,
    maskStudentName,
    slugifyCourse,
    generateChannelId,
    isValidChannelId,
    generateAlertId,
    getOrCreateDeviceId,
    detectDeviceType,
    getDeviceTypeLabel,
    toLocalISODate,
    toLocalHHMM,
    getGroupedClassrooms,
    buildClassroomUrl,
    buildSchoolPickerUrl,
    parseClassroomHash,
    unlockAudio,
    playClassroomChime,
    ensureFirestore,
    sendAlert,
    acknowledgeAlert,
    cancelAlert,
    remindAlert,
    upsertClassroomPresence,
    computeOnlineMap,
    subscribeSchoolAlerts,
    subscribeClassroomAlerts,
    subscribeSchoolPresence,
    purgeExpiredDailyData
  };
})(typeof window !== 'undefined' ? window : globalThis);
