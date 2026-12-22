/* ==========================================================================
   Aulya Pass · Lógica de Pantalla de Aula (EducaAndOS & Paneles Android)
   - Sin login obligatorio para docentes: se configura con enlace único #hash
   - Notificaciones flotantes del sistema + timbre suave sintetizado (Web Audio)
   - Latido de presencia en tiempo real (🟢 / ⚪ en Jefatura)
   - Wake Lock + reconexión automática + cambio automático de día a medianoche
   © 2026 Rafael Sánchez Guzmán. Todos los derechos reservados.
   ========================================================================== */
(function () {
  'use strict';

  const API = window.AulyaClassroomAlerts;
  const CFG_KEY = 'aulya_pass_classroom_cfg_v1';
  const THEME_KEY = 'aulya_pass_theme_v1';
  const SOUND_KEY = 'aulya_pass_aula_sound_v1';
  const COMPACT_KEY = 'aulya_pass_aula_compact_v1';

  const $ = (id) => document.getElementById(id);

  const dom = {
    courseTitle: $('aulaCourseTitle'),
    schoolSub: $('aulaSchoolSub'),
    connPill: $('aulaConnPill'),
    connLabel: $('aulaConnLabel'),
    btnToggleCompact: $('btnToggleCompact'),
    btnToggleSound: $('btnToggleSound'),
    btnToggleTheme: $('btnToggleTheme'),
    activateBanner: $('activateBanner'),
    activateBannerDesc: $('activateBannerDesc'),
    btnActivateAudioNotif: $('btnActivateAudioNotif'),
    rulesWarningBox: $('rulesWarningBox'),
    pickerView: $('pickerView'),
    pickerSchoolBadge: $('pickerSchoolBadge'),
    pickerStagesContainer: $('pickerStagesContainer'),
    btnOpenManualSetup: $('btnOpenManualSetup'),
    setupView: $('setupView'),
    setupForm: $('setupForm'),
    inputSetupLink: $('inputSetupLink'),
    inputSetupChannel: $('inputSetupChannel'),
    inputSetupCourse: $('inputSetupCourse'),
    inputSetupSchool: $('inputSetupSchool'),
    btnBackToPicker: $('btnBackToPicker'),
    pendingStack: $('pendingStack'),
    standbyCard: $('standbyCard'),
    aulaClock: $('aulaClock'),
    aulaDate: $('aulaDate'),
    standbyStatusText: $('standbyStatusText'),
    btnTestAlert: $('btnTestAlert'),
    btnChangeClassroom: $('btnChangeClassroom'),
    standbyDiagMeta: $('standbyDiagMeta'),
    todayCard: $('todayCard'),
    todayCardTitle: $('todayCardTitle'),
    todayList: $('todayList'),
    toast: $('aulaToast')
  };

  const state = {
    config: null, // { channelId, course, schoolName, stages, lines }
    schoolContext: null, // { channelId, schoolName, stages, lines } para el selector en 1 toque
    manualSetupForced: false,
    swReg: null,
    todayIso: API.toLocalISODate(),
    deviceId: API.getOrCreateDeviceId(),
    deviceType: API.detectDeviceType(),
    soundEnabled: true,
    audioUnlocked: false,
    compactMode: false,
    alerts: [],
    notifiedMap: new Map(), // alertId -> last remindCount notified
    reminderTimers: new Map(), // alertId -> [timeoutIds]
    unsubAlerts: null,
    heartbeatTimer: null,
    wakeLock: null,
    connStatus: 'connecting'
  };

  let toastTimer = null;
  function showToast(msg) {
    dom.toast.textContent = msg;
    dom.toast.classList.add('is-visible');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => dom.toast.classList.remove('is-visible'), 2800);
  }

  function escapeHtml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  // ========================================================================
  // Tema, modo compacto y sonido
  // ========================================================================
  function applyTheme(theme) {
    document.documentElement.setAttribute('data-theme', theme);
    try { localStorage.setItem(THEME_KEY, theme); } catch {}
  }

  function applyCompact(enabled) {
    state.compactMode = Boolean(enabled);
    document.body.classList.toggle('is-compact', state.compactMode);
    dom.btnToggleCompact.classList.toggle('is-active', state.compactMode);
    try { localStorage.setItem(COMPACT_KEY, state.compactMode ? '1' : '0'); } catch {}
  }

  function applySoundToggle(enabled) {
    state.soundEnabled = Boolean(enabled);
    dom.btnToggleSound.classList.toggle('is-active', state.soundEnabled);
    dom.btnToggleSound.textContent = state.soundEnabled ? '🔔 Sonido' : '🔕 Silencio';
    try { localStorage.setItem(SOUND_KEY, state.soundEnabled ? '1' : '0'); } catch {}
  }

  function updateActivationBanner() {
    if (!state.config) {
      dom.activateBanner.hidden = true;
      return;
    }
    const notifSupported = 'Notification' in window;
    const notifGranted = !notifSupported || Notification.permission === 'granted';
    const notifDenied = notifSupported && Notification.permission === 'denied';

    if (state.audioUnlocked && (notifGranted || notifDenied)) {
      dom.activateBanner.hidden = true;
      return;
    }

    dom.activateBanner.hidden = false;
    if (notifDenied) {
      dom.activateBannerDesc.textContent = 'Pulsa una vez para activar el timbre suave (las notificaciones del navegador están bloqueadas en la barra de dirección).';
      dom.btnActivateAudioNotif.textContent = 'Activar sonido del timbre';
    } else {
      dom.activateBannerDesc.textContent = 'Pulsa una vez para permitir el timbre suave y las notificaciones flotantes encima de cualquier programa (EducaAndOS / Android).';
      dom.btnActivateAudioNotif.textContent = 'Activar sonido y notificaciones';
    }
  }

  async function requestWakeLock() {
    if (!('wakeLock' in navigator) || document.visibilityState !== 'visible') return;
    try {
      state.wakeLock = await navigator.wakeLock.request('screen');
      state.wakeLock.addEventListener('release', () => { state.wakeLock = null; });
    } catch {}
  }

  async function activateAudioAndNotifications() {
    state.audioUnlocked = API.unlockAudio();
    if ('Notification' in window && Notification.permission === 'default') {
      try {
        await Notification.requestPermission();
      } catch {}
    }
    await registerServiceWorker();
    requestWakeLock();
    if (state.soundEnabled) API.playClassroomChime('ack');
    updateActivationBanner();
    updateStandbyDiagMeta();
    showToast('Avisos activados en esta pantalla');
  }

  // ========================================================================
  // Configuración de Aula (desde #hash o localStorage)
  // ========================================================================
  function loadClassroomConfig() {
    const fromHash = API.parseClassroomHash(window.location.hash);

    // 1. Enlace directo de un aula concreta (#ch=...&c=5.º Primaria B...)
    if (fromHash && API.isValidChannelId(fromHash.channelId) && fromHash.course) {
      const cfg = {
        channelId: fromHash.channelId,
        course: fromHash.course,
        schoolName: fromHash.schoolName || 'Aulya Pass',
        stages: fromHash.stages,
        lines: fromHash.lines
      };
      state.schoolContext = {
        channelId: cfg.channelId,
        schoolName: cfg.schoolName,
        stages: cfg.stages,
        lines: cfg.lines
      };
      try { localStorage.setItem(CFG_KEY, JSON.stringify(cfg)); } catch {}
      return cfg;
    }

    // 2. Enlace único del claustro (#ch=...&s=...&st=...&l=... sin curso)
    if (fromHash && API.isValidChannelId(fromHash.channelId) && !fromHash.course) {
      state.schoolContext = {
        channelId: fromHash.channelId,
        schoolName: fromHash.schoolName || 'Aulya Pass',
        stages: fromHash.stages,
        lines: fromHash.lines
      };
      // Si este equipo ya eligió su aula para este mismo colegio, entrar directo
      try {
        const raw = localStorage.getItem(CFG_KEY);
        if (raw) {
          const parsed = JSON.parse(raw);
          if (parsed && parsed.channelId === fromHash.channelId && parsed.course) {
            const merged = {
              ...parsed,
              schoolName: fromHash.schoolName || parsed.schoolName || 'Aulya Pass',
              stages: fromHash.stages,
              lines: fromHash.lines
            };
            localStorage.setItem(CFG_KEY, JSON.stringify(merged));
            return merged;
          }
        }
      } catch {}
      return null;
    }

    // 3. Sin hash: recuperar la última aula configurada en este equipo
    try {
      const raw = localStorage.getItem(CFG_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && API.isValidChannelId(parsed.channelId) && parsed.course) {
          state.schoolContext = {
            channelId: parsed.channelId,
            schoolName: parsed.schoolName || 'Aulya Pass',
            stages: parsed.stages || ['infantil', 'primaria'],
            lines: parsed.lines || 2
          };
          return parsed;
        }
      }
    } catch {}

    return null;
  }

  function saveClassroomConfig(cfg) {
    state.config = cfg;
    state.schoolContext = {
      channelId: cfg.channelId,
      schoolName: cfg.schoolName || 'Aulya Pass',
      stages: cfg.stages || ['infantil', 'primaria'],
      lines: cfg.lines || 2
    };
    state.manualSetupForced = false;
    try { localStorage.setItem(CFG_KEY, JSON.stringify(cfg)); } catch {}
    const hashUrl = API.buildClassroomUrl(cfg);
    try {
      const u = new URL(hashUrl);
      if (window.history && window.history.replaceState) {
        window.history.replaceState(null, '', window.location.pathname + u.hash);
      }
    } catch {}
  }

  // ========================================================================
  // Service Worker + Notificación del sistema (Android Panel & EducaAndOS)
  // ========================================================================
  async function registerServiceWorker() {
    if (!('serviceWorker' in navigator)) return null;
    try {
      const reg = await navigator.serviceWorker.register('./sw.js?v=1');
      state.swReg = reg;
      updateStandbyDiagMeta();
      return reg;
    } catch {
      return null;
    }
  }

  function updateStandbyDiagMeta() {
    if (!dom.standbyDiagMeta || !state.config) return;
    const chTail = String(state.config.channelId || '').slice(-6);
    const notifPerm = !('Notification' in window)
      ? 'No soportadas'
      : (Notification.permission === 'granted'
          ? '✓ Activas'
          : (Notification.permission === 'denied' ? '🚫 Bloqueadas en navegador' : '⚠️ Pendientes de activar'));
    const swStatus = state.swReg ? 'SW listo' : 'Modo estándar';
    dom.standbyDiagMeta.textContent = `Canal …${chTail} · Notificaciones: ${notifPerm} · ${swStatus}`;
  }

  async function fireSystemNotification(title, body, tag) {
    if (!('Notification' in window)) {
      return { ok: false, reason: 'unsupported' };
    }
    if (Notification.permission !== 'granted') {
      return { ok: false, reason: Notification.permission };
    }

    const options = {
      body,
      icon: 'icons/icon-192.png?v=3',
      badge: 'icons/favicon-32.png?v=3',
      tag: tag || 'aulya-pass-alert',
      renotify: true,
      requireInteraction: true,
      vibrate: [220, 100, 220],
      data: { url: window.location.href }
    };

    // 1. En Android Chrome/Chromium (paneles interactivos y tablets),
    //    new Notification() lanza Illegal constructor: hay que usar ServiceWorker.showNotification()
    if ('serviceWorker' in navigator) {
      try {
        const reg = state.swReg || (await registerServiceWorker()) || (await navigator.serviceWorker.ready);
        if (reg && typeof reg.showNotification === 'function') {
          await reg.showNotification(title, options);
          return { ok: true, via: 'service-worker' };
        }
      } catch {}
    }

    // 2. Respaldo directo para escritorio (Firefox / Chromium EducaAndOS)
    try {
      const notif = new Notification(title, options);
      notif.onclick = () => {
        try { window.focus(); } catch {}
        notif.close();
      };
      return { ok: true, via: 'window' };
    } catch (err) {
      return { ok: false, reason: (err && err.message) || 'error' };
    }
  }

  function clearRemindersFor(alertId) {
    const timers = state.reminderTimers.get(alertId);
    if (timers) {
      timers.forEach((t) => clearTimeout(t));
      state.reminderTimers.delete(alertId);
    }
  }

  function scheduleGentleReminders(alert) {
    clearRemindersFor(alert.id);
    // 2 recordatorios suaves (25 s y 55 s) si todavía sigue pendiente
    const delays = [25000, 55000];
    const timers = delays.map((ms) =>
      setTimeout(() => {
        const current = state.alerts.find((a) => a.id === alert.id);
        if (!current || current.status !== 'pending') {
          clearRemindersFor(alert.id);
          return;
        }
        if (state.soundEnabled) API.playClassroomChime('alert');
      }, ms)
    );
    state.reminderTimers.set(alert.id, timers);
  }

  function notifyForNewOrRemindedAlerts(alerts) {
    const activeIds = new Set();

    for (const alert of alerts) {
      if (alert.status !== 'pending') {
        clearRemindersFor(alert.id);
        continue;
      }
      activeIds.add(alert.id);
      const remindVersion = Number(alert.remindCount || 0);
      const prevVersion = state.notifiedMap.get(alert.id);

      if (prevVersion === undefined || remindVersion > prevVersion) {
        state.notifiedMap.set(alert.id, remindVersion);
        if (state.soundEnabled) API.playClassroomChime('alert');
        const prefix = remindVersion > 0 ? 'Recordatorio · ' : '';
        fireSystemNotification(
          `🔔 ${prefix}Recogida en ${alert.course}`,
          `${alert.studentShort} — Debe bajar a ${alert.destination || 'Secretaría / Conserjería'}`,
          `aulya-alert-${alert.id}`
        );
        scheduleGentleReminders(alert);
      }
    }

    // Limpiar temporizadores de avisos que ya no estén pendientes
    for (const id of Array.from(state.reminderTimers.keys())) {
      if (!activeIds.has(id)) clearRemindersFor(id);
    }
  }

  // ========================================================================
  // Renderizado de la interfaz de aula
  // ========================================================================
  function updateConnectionUI(status) {
    state.connStatus = status;
    dom.connPill.classList.remove('is-online', 'is-error');
    dom.rulesWarningBox.hidden = true;

    if (status === 'connected') {
      dom.connPill.classList.add('is-online');
      dom.connLabel.textContent = `Conectado · ${API.getDeviceTypeLabel(state.deviceType)}`;
    } else if (status === 'permission-denied') {
      dom.connPill.classList.add('is-error');
      dom.connLabel.textContent = 'Reglas Firestore pendientes';
      dom.rulesWarningBox.hidden = false;
    } else if (status === 'local') {
      dom.connLabel.textContent = `Modo local · ${API.getDeviceTypeLabel(state.deviceType)}`;
    } else if (status === 'error') {
      dom.connPill.classList.add('is-error');
      dom.connLabel.textContent = 'Sin conexión (reintentando…)';
    } else {
      dom.connLabel.textContent = 'Conectando…';
    }
  }

  function updateDocumentTitle(pendingAlerts) {
    const course = (state.config && state.config.course) || 'Aula';
    if (pendingAlerts.length > 0) {
      document.title = `🔔 (${pendingAlerts.length}) ${pendingAlerts[0].studentShort} · ${course}`;
    } else {
      document.title = `Avisos · ${course} · Aulya Pass`;
    }
  }

  function renderSchoolPicker() {
    if (!state.schoolContext || !dom.pickerView || !dom.pickerStagesContainer) return;
    const ctx = state.schoolContext;
    dom.courseTitle.textContent = ctx.schoolName || 'Aulya Pass';
    dom.schoolSub.textContent = 'Selecciona tu aula en este equipo';
    if (dom.pickerSchoolBadge) dom.pickerSchoolBadge.textContent = ctx.schoolName || 'Aulya Pass';
    document.title = `Elegir aula · ${ctx.schoolName || 'Aulya Pass'}`;

    const groups = API.getGroupedClassrooms(ctx.stages, ctx.lines);
    dom.pickerStagesContainer.innerHTML = groups
      .map(
        (g) => `
          <div class="picker-stage-group">
            <div class="picker-stage-label">${escapeHtml(g.label)}</div>
            <div class="picker-grid">
              ${g.classrooms
                .map((c) => `<button type="button" class="picker-btn" data-pick-course="${escapeHtml(c)}">${escapeHtml(c)}</button>`)
                .join('')}
            </div>
          </div>`
      )
      .join('');

    dom.pickerStagesContainer.querySelectorAll('[data-pick-course]').forEach((btn) => {
      btn.addEventListener('click', async () => {
        const course = btn.dataset.pickCourse;
        saveClassroomConfig({
          channelId: ctx.channelId,
          course,
          schoolName: ctx.schoolName || 'Aulya Pass',
          stages: ctx.stages,
          lines: ctx.lines
        });
        await activateAudioAndNotifications();
        startLiveConnection();
        showToast(`Aula ${course} guardada en este equipo`);
      });
    });
  }

  function renderAlerts() {
    if (!state.config) {
      const showPicker = Boolean(state.schoolContext && !state.manualSetupForced);
      if (dom.pickerView) dom.pickerView.hidden = !showPicker;
      dom.setupView.hidden = showPicker;
      if (dom.btnBackToPicker) dom.btnBackToPicker.hidden = !state.schoolContext;
      dom.pendingStack.hidden = true;
      dom.standbyCard.hidden = true;
      dom.todayCard.hidden = true;
      if (showPicker) renderSchoolPicker();
      return;
    }

    if (dom.pickerView) dom.pickerView.hidden = true;
    dom.setupView.hidden = true;
    const pending = state.alerts.filter((a) => a.status === 'pending');
    const resolved = state.alerts.filter((a) => a.status === 'acknowledged' || a.status === 'cancelled');

    updateDocumentTitle(pending);

    if (pending.length > 0) {
      dom.pendingStack.hidden = false;
      dom.standbyCard.hidden = true;
      dom.pendingStack.innerHTML = pending
        .map((a) => {
          const sourceLabel = a.source === 'rapido' ? 'Aviso rápido' : 'Salida registrada';
          const remindTag = a.remindCount > 0 ? ` · Reaviso ${a.remindCount}` : '';
          return `
            <article class="alert-hero-card" data-alert-id="${escapeHtml(a.id)}">
              <div class="alert-hero-top">
                <span class="alert-badge-live">
                  <span class="alert-pulse-dot" aria-hidden="true"></span>
                  <span>${escapeHtml(sourceLabel)}${escapeHtml(remindTag)}</span>
                </span>
                <span class="alert-time-chip">${escapeHtml(a.time || '')}</span>
              </div>
              <h1 class="alert-student-name">${escapeHtml(a.studentShort)}</h1>
              <p class="alert-instruction">
                Debe bajar a <strong>${escapeHtml(a.destination || 'Secretaría / Conserjería')}</strong>
              </p>
              <button type="button" class="btn-ack-big" data-ack-id="${escapeHtml(a.id)}">
                <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                  <polyline points="20 6 9 17 4 12"></polyline>
                </svg>
                <span>Entendido · Ya baja</span>
              </button>
            </article>`;
        })
        .join('');

      dom.pendingStack.querySelectorAll('[data-ack-id]').forEach((btn) => {
        btn.addEventListener('click', async () => {
          const id = btn.dataset.ackId;
          btn.disabled = true;
          try {
            state.audioUnlocked = API.unlockAudio();
            clearRemindersFor(id);
            if (state.soundEnabled) API.playClassroomChime('ack');
            const res = await API.acknowledgeAlert({
              channelId: state.config.channelId,
              alertId: id,
              acknowledgedBy: API.getDeviceTypeLabel(state.deviceType)
            });
            if (res && res.ok) {
              showToast('Confirmado a Jefatura · Ya baja');
            } else {
              showToast('Confirmado · Ya baja');
            }
          } finally {
            btn.disabled = false;
          }
        });
      });
    } else {
      dom.pendingStack.hidden = true;
      dom.pendingStack.innerHTML = '';
      dom.standbyCard.hidden = false;
    }

    if (resolved.length > 0) {
      dom.todayCard.hidden = false;
      dom.todayCardTitle.textContent = `Avisos atendidos hoy (${resolved.length})`;
      dom.todayList.innerHTML = resolved
        .slice(0, 12)
        .map((a) => {
          const isCancelled = a.status === 'cancelled';
          const statusLabel = isCancelled
            ? 'Cancelado'
            : `✓ Ya bajó${a.acknowledgedTime ? ` (${a.acknowledgedTime})` : ''}`;
          return `
            <div class="today-row">
              <div class="today-row-main">
                <span style="font-variant-numeric:tabular-nums;color:var(--text-tertiary);font-weight:600;">${escapeHtml(a.time || '')}</span>
                <span class="today-row-name">${escapeHtml(a.studentShort)}</span>
                <span class="today-row-dest">→ ${escapeHtml(a.destination || 'Secretaría')}</span>
              </div>
              <span class="today-row-status${isCancelled ? ' is-cancelled' : ''}">${escapeHtml(statusLabel)}</span>
            </div>`;
        })
        .join('');
    } else {
      dom.todayCard.hidden = true;
    }
  }

  // ========================================================================
  // Reloj y cambio de día automático (limpieza diaria a medianoche)
  // ========================================================================
  function updateClock() {
    const now = new Date();
    dom.aulaClock.textContent = API.toLocalHHMM(now);
    const formatted = now.toLocaleDateString('es-ES', {
      weekday: 'long',
      day: 'numeric',
      month: 'long'
    });
    dom.aulaDate.textContent = formatted.charAt(0).toUpperCase() + formatted.slice(1);

    const nextIso = API.toLocalISODate(now);
    if (nextIso !== state.todayIso) {
      state.todayIso = nextIso;
      state.alerts = [];
      state.notifiedMap.clear();
      if (state.config) startLiveConnection();
    }
  }

  // ========================================================================
  // Conexión en tiempo real y latido de presencia
  // ========================================================================
  function stopLiveConnection() {
    if (typeof state.unsubAlerts === 'function') {
      state.unsubAlerts();
      state.unsubAlerts = null;
    }
    if (state.heartbeatTimer) {
      clearInterval(state.heartbeatTimer);
      state.heartbeatTimer = null;
    }
  }

  function sendPresence(online = true) {
    if (!state.config) return;
    API.upsertClassroomPresence({
      channelId: state.config.channelId,
      course: state.config.course,
      deviceId: state.deviceId,
      deviceType: state.deviceType,
      online
    }).catch(() => {});
  }

  function startLiveConnection() {
    stopLiveConnection();
    if (!state.config) {
      renderAlerts();
      updateActivationBanner();
      return;
    }

    dom.courseTitle.textContent = state.config.course;
    dom.schoolSub.textContent = `${state.config.schoolName || 'Aulya Pass'} · Pantalla de aula`;
    updateActivationBanner();
    updateStandbyDiagMeta();

    const courseSlug = API.slugifyCourse(state.config.course);
    state.unsubAlerts = API.subscribeClassroomAlerts(
      state.config.channelId,
      courseSlug,
      state.todayIso,
      (alerts) => {
        state.alerts = alerts;
        notifyForNewOrRemindedAlerts(alerts);
        renderAlerts();
      },
      (status) => {
        updateConnectionUI(status);
        updateStandbyDiagMeta();
      }
    );

    sendPresence(true);
    state.heartbeatTimer = setInterval(() => sendPresence(true), 45000);
  }

  // ========================================================================
  // Eventos
  // ========================================================================
  function bindEvents() {
    dom.btnActivateAudioNotif.addEventListener('click', activateAudioAndNotifications);

    // Desbloquear audio al primer toque en cualquier botón
    document.addEventListener('pointerdown', () => {
      if (!state.audioUnlocked) {
        state.audioUnlocked = API.unlockAudio();
        updateActivationBanner();
      }
    }, { passive: true });

    dom.btnToggleCompact.addEventListener('click', () => applyCompact(!state.compactMode));
    dom.btnToggleSound.addEventListener('click', () => {
      state.audioUnlocked = API.unlockAudio();
      applySoundToggle(!state.soundEnabled);
      if (state.soundEnabled) API.playClassroomChime('ack');
    });
    dom.btnToggleTheme.addEventListener('click', () => {
      const current = document.documentElement.getAttribute('data-theme');
      applyTheme(current === 'dark' ? 'light' : 'dark');
    });

    dom.btnTestAlert.addEventListener('click', async () => {
      await activateAudioAndNotifications();
      if (state.soundEnabled) API.playClassroomChime('alert');
      const res = await fireSystemNotification(
        `🔔 Prueba de aviso · ${(state.config && state.config.course) || 'Aula'}`,
        'Mateo F. L. — Debe bajar a Secretaría / Conserjería (prueba)',
        'aulya-pass-test'
      );
      updateStandbyDiagMeta();
      if (res && res.ok) {
        showToast('✓ Prueba enviada: timbre y notificación activos');
      } else if (res && res.reason === 'denied') {
        showToast('⚠️ Notificaciones bloqueadas: actívalas en Chrome/Android');
      } else {
        showToast('Timbre probado · Revisa los permisos de notificación en Android');
      }
    });

    dom.btnChangeClassroom.addEventListener('click', () => {
      if (state.config) sendPresence(false);
      stopLiveConnection();
      dom.inputSetupChannel.value = (state.config && state.config.channelId) || (state.schoolContext && state.schoolContext.channelId) || '';
      dom.inputSetupCourse.value = (state.config && state.config.course) || '';
      dom.inputSetupSchool.value = (state.config && state.config.schoolName) || (state.schoolContext && state.schoolContext.schoolName) || '';
      dom.inputSetupLink.value = '';
      state.config = null;
      state.manualSetupForced = false;
      updateActivationBanner();
      renderAlerts();
    });

    if (dom.btnOpenManualSetup) {
      dom.btnOpenManualSetup.addEventListener('click', () => {
        state.manualSetupForced = true;
        if (state.schoolContext) {
          dom.inputSetupChannel.value = state.schoolContext.channelId || '';
          dom.inputSetupSchool.value = state.schoolContext.schoolName || '';
        }
        renderAlerts();
      });
    }

    if (dom.btnBackToPicker) {
      dom.btnBackToPicker.addEventListener('click', () => {
        state.manualSetupForced = false;
        renderAlerts();
      });
    }

    dom.inputSetupLink.addEventListener('input', () => {
      const raw = dom.inputSetupLink.value.trim();
      const hashIdx = raw.indexOf('#');
      if (hashIdx === -1) return;
      const parsed = API.parseClassroomHash(raw.slice(hashIdx));
      if (parsed && API.isValidChannelId(parsed.channelId)) {
        if (parsed.channelId) dom.inputSetupChannel.value = parsed.channelId;
        if (parsed.course) dom.inputSetupCourse.value = parsed.course;
        if (parsed.schoolName) dom.inputSetupSchool.value = parsed.schoolName;
        if (!parsed.course) {
          state.schoolContext = {
            channelId: parsed.channelId,
            schoolName: parsed.schoolName || 'Aulya Pass',
            stages: parsed.stages,
            lines: parsed.lines
          };
          state.manualSetupForced = false;
          renderAlerts();
        }
      }
    });

    dom.setupForm.addEventListener('submit', async (e) => {
      e.preventDefault();
      const channelId = dom.inputSetupChannel.value.trim();
      const course = dom.inputSetupCourse.value.trim();
      const schoolName = dom.inputSetupSchool.value.trim() || 'Aulya Pass';
      if (!API.isValidChannelId(channelId)) {
        showToast('El código de canal debe empezar por ap_ (copia el enlace desde Aulya Pass)');
        return;
      }
      if (!course) {
        showToast('Escribe el nombre exacto del aula (ej. 5.º Primaria B)');
        return;
      }
      saveClassroomConfig({
        channelId,
        course,
        schoolName,
        stages: (state.schoolContext && state.schoolContext.stages) || ['infantil', 'primaria'],
        lines: (state.schoolContext && state.schoolContext.lines) || 2
      });
      await activateAudioAndNotifications();
      startLiveConnection();
      showToast(`Aula ${course} conectada`);
    });

    window.addEventListener('hashchange', () => {
      const next = loadClassroomConfig();
      state.config = next;
      state.manualSetupForced = false;
      startLiveConnection();
    });

    document.addEventListener('visibilitychange', () => {
      if (document.visibilityState === 'visible') {
        requestWakeLock();
        sendPresence(true);
      }
    });

    window.addEventListener('online', () => {
      sendPresence(true);
      showToast('Conexión recuperada');
    });

    const markOffline = () => sendPresence(false);
    window.addEventListener('pagehide', markOffline);
    window.addEventListener('beforeunload', markOffline);
  }

  // ========================================================================
  // Arranque
  // ========================================================================
  function init() {
    const savedTheme = localStorage.getItem(THEME_KEY);
    if (savedTheme === 'dark' || savedTheme === 'light') {
      applyTheme(savedTheme);
    } else if (window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches) {
      applyTheme('dark');
    } else {
      applyTheme('light');
    }

    applySoundToggle(localStorage.getItem(SOUND_KEY) !== '0');
    applyCompact(localStorage.getItem(COMPACT_KEY) === '1');

    registerServiceWorker();
    state.config = loadClassroomConfig();
    bindEvents();
    updateClock();
    setInterval(updateClock, 15000);
    startLiveConnection();
  }

  init();
})();
