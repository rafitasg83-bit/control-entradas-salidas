/* ==========================================================================
   Aulya Suite · Unified Firebase Auth (@g.educaand.es / Email) + Cloud Run License Gate
   Includes eager SDK preload & redirect fallback for iPad / iPhone Safari.
   © 2026 Rafael Sánchez Guzmán. Todos los derechos reservados.
   ========================================================================== */
(function () {
  const cfg = window.AULYA_LICENSE_CONFIG || {};
  const APP_ID = cfg.appId || 'seneca';
  const STORAGE_KEY = `aulya_license_state_${APP_ID}_v1`;
  const PENDING_CODE_KEY = `aulya_pending_code_${APP_ID}_v1`;
  const DEMO_DISMISSED_KEY = `aulya_demo_dismissed_${APP_ID}_v1`;
  const SUPER_LICENSE_EMAILS = Array.isArray(cfg.superLicenseEmails)
    ? cfg.superLicenseEmails.map((e) => String(e || '').trim().toLowerCase()).filter(Boolean)
    : [];

  let firebaseAuth = null;
  let firebaseLoadedPromise = null;
  const listeners = new Set();

  function isSuperLicenseEmail(email) {
    const clean = String(email || '').trim().toLowerCase();
    return Boolean(clean && SUPER_LICENSE_EMAILS.includes(clean));
  }

  function loadStoredLicense() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (!raw) return null;
      const parsed = JSON.parse(raw);
      if (parsed && parsed.expiresAt && Date.now() > new Date(parsed.expiresAt).getTime()) {
        localStorage.removeItem(STORAGE_KEY);
        return null;
      }
      return parsed;
    } catch {
      return null;
    }
  }

  let licenseState = loadStoredLicense();

  function saveLicense(data) {
    licenseState = data;
    try {
      if (data) localStorage.setItem(STORAGE_KEY, JSON.stringify(data));
      else localStorage.removeItem(STORAGE_KEY);
    } catch {}
    notifyListeners();
  }

  function isFirebaseConfigured() {
    const fc = cfg.firebaseConfig || {};
    return Boolean(fc.apiKey && fc.authDomain && fc.projectId);
  }

  function isBackendConfigured() {
    return Boolean(cfg.backendUrl);
  }

  function isUnlocked() {
    if (cfg.demoModeEnabled === false) return true;
    return Boolean(licenseState && licenseState.allowed === true);
  }

  function notifyListeners() {
    renderDemoBanner();
    syncWelcomeGateState();
    listeners.forEach((fn) => {
      try { fn(getStatus()); } catch {}
    });
  }

  function getStatus() {
    const lic = licenseState || {};
    return {
      unlocked: isUnlocked(),
      configured: isFirebaseConfigured() && isBackendConfigured(),
      email: lic.email || '',
      displayName: lic.displayName || '',
      schoolName: lic.schoolName || '',
      plan: lic.plan || '',
      license: licenseState
    };
  }

  // Preload Firebase v10 compat SDK immediately when configured so iPad Safari
  // preserves the user click gesture for signInWithPopup.
  function ensureFirebase() {
    if (firebaseAuth) return Promise.resolve(firebaseAuth);
    if (!isFirebaseConfigured()) {
      return Promise.reject(new Error('Falta configurar firebaseConfig en aulya-license-config.js.'));
    }
    if (firebaseLoadedPromise) return firebaseLoadedPromise;

    const loadScript = (src) => new Promise((resolve, reject) => {
      const s = document.createElement('script');
      s.src = src;
      s.async = true;
      s.onload = resolve;
      s.onerror = () => reject(new Error('No se pudo cargar Firebase Auth. Comprueba tu conexión a internet.'));
      document.head.appendChild(s);
    });

    firebaseLoadedPromise = loadScript('https://www.gstatic.com/firebasejs/10.14.1/firebase-app-compat.js')
      .then(() => loadScript('https://www.gstatic.com/firebasejs/10.14.1/firebase-auth-compat.js'))
      .then(() => {
        const fb = window.firebase;
        const app = fb.apps.length ? fb.app() : fb.initializeApp(cfg.firebaseConfig);
        firebaseAuth = app.auth();
        return firebaseAuth;
      });
    return firebaseLoadedPromise;
  }

  async function verifyWithCloudRun(idToken, schoolCode, userEmail) {
    if (!isBackendConfigured()) {
      throw new Error(`Sesión iniciada (${userEmail || 'usuario'}), pero falta configurar backendUrl en aulya-license-config.js.`);
    }
    const base = String(cfg.backendUrl || '').replace(/\/+$/, '');
    const endpoint = cfg.verifyEndpoint || '/api/suite/verify-access';
    let res;
    try {
      res = await fetch(`${base}${endpoint}`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'Authorization': `Bearer ${idToken}`
        },
        body: JSON.stringify({
          app: APP_ID,
          code: (schoolCode || '').trim().toUpperCase() || undefined
        })
      });
    } catch {
      throw new Error(`Sesión de Google verificada (${userEmail || 'cuenta'}), pero no se pudo conectar con ${base}${endpoint}. Comprueba que suiteAccessRouter.js está montado en tu Cloud Run con CORS activo.`);
    }
    if (res.status === 404) {
      throw new Error(`Sesión de Google verificada (${userEmail || 'cuenta'}), pero falta montar la ruta ${endpoint} en tu servidor Express de Cloud Run (archivo suiteAccessRouter.js).`);
    }
    const data = await res.json().catch(() => ({}));
    if (!res.ok || !data.allowed) {
      const msg = data.message || 'Tu cuenta aún no tiene licencia activa para esta app. Introduce el código de tu centro o solicítalo en aulya.es.';
      throw new Error(msg);
    }
    return data;
  }

  let modalEl = null;
  function ensureModal() {
    if (modalEl) return modalEl;
    const wrap = document.createElement('div');
    wrap.id = 'aulyaAuthModal';
    wrap.className = 'aulya-auth-backdrop';
    wrap.hidden = true;
    wrap.setAttribute('role', 'dialog');
    wrap.setAttribute('aria-modal', 'true');
    wrap.setAttribute('aria-labelledby', 'aulyaAuthTitle');

    const reqUrl = cfg.requestLicenseUrl || 'https://aulya.es/#contacto';
    wrap.innerHTML = `
      <div class="aulya-auth-sheet">
        <div class="aulya-auth-head">
          <div class="aulya-auth-head-icon">
            <img src="${cfg.iconUrl || './icons/icon-192.png'}" alt="" width="44" height="44" />
          </div>
          <div>
            <h2 id="aulyaAuthTitle" class="aulya-auth-head-title">${cfg.demoModalHeadline || 'Acceso Ecosistema Aulya'}</h2>
            <span class="aulya-auth-head-sub">${cfg.appName || 'Aulya Suite'} · Licencia de centro</span>
          </div>
          <button type="button" id="aulyaAuthCloseBtn" class="aulya-auth-close" aria-label="Cerrar acceso">
            <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round">
              <line x1="18" y1="6" x2="6" y2="18"></line>
              <line x1="6" y1="6" x2="18" y2="18"></line>
            </svg>
          </button>
        </div>

        <div class="aulya-auth-body">
          <p id="aulyaAuthReason" class="aulya-auth-reason" hidden></p>
          <p id="aulyaAuthStatus" class="aulya-auth-status" role="alert"></p>
          <p class="aulya-auth-intro">${cfg.demoModalSubtitle || 'Inicia sesión con tu cuenta @g.educaand.es o correo verificado.'}</p>

          <div class="aulya-auth-field">
            <label for="aulyaSchoolCodeInput">Código de centro / licencia <span style="font-weight:400;opacity:0.75;">(opcional si tu colegio ya está aceptado)</span></label>
            <input id="aulyaSchoolCodeInput" type="text" class="aulya-auth-input" autocomplete="off" placeholder="Ej. AULYA-2026-XXXX" style="text-transform:uppercase;" />
          </div>

          <button type="button" id="aulyaGoogleSignInBtn" class="aulya-google-btn">
            <svg width="18" height="18" viewBox="0 0 24 24" aria-hidden="true">
              <path fill="#4285F4" d="M23.49 12.27c0-.79-.07-1.54-.2-2.27H12v4.3h6.44a5.5 5.5 0 0 1-2.39 3.61v3h3.87c2.26-2.08 3.57-5.15 3.57-8.64z"/>
              <path fill="#34A853" d="M12 24c3.24 0 5.95-1.07 7.93-2.91l-3.87-3c-1.07.72-2.44 1.15-4.06 1.15-3.12 0-5.77-2.11-6.71-4.95H1.29v3.1A12 12 0 0 0 12 24z"/>
              <path fill="#FBBC05" d="M5.29 14.29A7.18 7.18 0 0 1 4.91 12c0-.8.14-1.57.38-2.29V6.61H1.29A12 12 0 0 0 0 12c0 1.94.46 3.77 1.29 5.39l4-3.1z"/>
              <path fill="#EA4335" d="M12 4.76c1.76 0 3.34.61 4.58 1.8l3.44-3.44C17.95 1.19 15.24 0 12 0A12 12 0 0 0 1.29 6.61l4 3.1C6.23 6.87 8.88 4.76 12 4.76z"/>
            </svg>
            <span>Continuar con Google (@g.educaand.es)</span>
          </button>

          <div class="aulya-auth-divider">o accede con correo y contraseña</div>

          <form id="aulyaEmailForm" style="display:flex;flex-direction:column;gap:10px;">
            <div class="aulya-auth-field">
              <label for="aulyaEmailInput">Correo electrónico</label>
              <input id="aulyaEmailInput" type="email" class="aulya-auth-input" autocomplete="email" required placeholder="nombre@g.educaand.es" />
            </div>
            <div class="aulya-auth-field">
              <label for="aulyaPassInput">Contraseña</label>
              <input id="aulyaPassInput" type="password" class="aulya-auth-input" autocomplete="current-password" required placeholder="••••••••" />
            </div>
            <button type="submit" id="aulyaEmailSubmitBtn" class="aulya-email-submit">Iniciar sesión y verificar licencia</button>
          </form>

          <div class="aulya-auth-footer">
            ¿Tu colegio aún no tiene código de acceso?
            <a href="${reqUrl}" target="_blank" rel="noopener noreferrer">Solicitar licencia o prueba en aulya.es →</a>
          </div>
        </div>
      </div>
    `;
    document.body.appendChild(wrap);
    modalEl = wrap;

    const statusEl = wrap.querySelector('#aulyaAuthStatus');
    const codeInput = wrap.querySelector('#aulyaSchoolCodeInput');
    const setStatus = (msg, type) => {
      statusEl.textContent = msg || '';
      statusEl.className = `aulya-auth-status${type ? ` is-${type}` : ''}`;
      if (msg) statusEl.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
    };
    wrap._setStatus = setStatus;

    const closeModal = () => {
      wrap.hidden = true;
      setStatus('', '');
    };

    wrap.querySelector('#aulyaAuthCloseBtn').addEventListener('click', closeModal);
    wrap.addEventListener('click', (e) => { if (e.target === wrap) closeModal(); });
    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape' && !wrap.hidden) closeModal();
    });

    async function completeAuth(user, overrideCode) {
      if (!user) throw new Error('No se pudo completar el inicio de sesión.');
      const isPasswordProvider = (user.providerData || []).some((p) => p.providerId === 'password');
      if (isPasswordProvider && !user.emailVerified) {
        throw new Error('Debes verificar tu correo electrónico antes de acceder (revisa tu bandeja de entrada).');
      }
      const isSuperOwner = isSuperLicenseEmail(user.email);
      setStatus(`Conectado como ${user.email || 'usuario'}. Verificando licencia en Aulya...`, 'info');
      const idToken = await user.getIdToken(true);
      const code = overrideCode !== undefined ? overrideCode : codeInput.value;

      let verified = null;
      let backendError = null;
      try {
        verified = await verifyWithCloudRun(idToken, code, user.email);
      } catch (err) {
        backendError = err;
      }

      if (isSuperOwner && (!verified || !verified.allowed)) {
        saveLicense({
          allowed: true,
          email: user.email || '',
          displayName: user.displayName || 'Rafael Sánchez Guzmán',
          schoolName: (verified && verified.schoolName) || 'Aulya · Propietario',
          plan: 'superlicencia',
          tabletToken: (verified && verified.tabletToken) || '',
          expiresAt: null,
          verifiedAt: new Date().toISOString()
        });
        setStatus('¡Superlicencia Aulya verificada! Tablet activada sin límites.', 'info');
        setTimeout(closeModal, 600);
        return;
      }

      if (backendError) throw backendError;

      saveLicense({
        allowed: true,
        email: user.email || '',
        displayName: user.displayName || '',
        schoolName: verified.schoolName || (isSuperOwner ? 'Aulya · Propietario' : 'Centro autorizado'),
        plan: isSuperOwner ? 'superlicencia' : (verified.plan || 'licencia'),
        tabletToken: verified.tabletToken || '',
        expiresAt: verified.expiresAt || null,
        verifiedAt: new Date().toISOString()
      });
      setStatus(`¡Acceso concedido! ${verified.schoolName || 'Licencia activa'}.`, 'info');
      setTimeout(closeModal, 650);
    }
    wrap._completeAuth = completeAuth;

    wrap.querySelector('#aulyaGoogleSignInBtn').addEventListener('click', async () => {
      setStatus('', '');
      if (!isFirebaseConfigured()) {
        setStatus('Falta configurar firebaseConfig en aulya-license-config.js.', 'error');
        return;
      }
      try {
        setStatus('Abriendo inicio de sesión de Google...', 'info');
        const auth = await ensureFirebase();
        const provider = new window.firebase.auth.GoogleAuthProvider();
        provider.setCustomParameters({ prompt: 'select_account' });
        try {
          const result = await auth.signInWithPopup(provider);
          await completeAuth(result.user);
        } catch (popErr) {
          const code = popErr && popErr.code ? popErr.code : '';
          if (code === 'auth/popup-blocked' || code === 'auth/operation-not-supported-in-this-environment') {
            try { sessionStorage.setItem(PENDING_CODE_KEY, codeInput.value || ''); } catch {}
            setStatus('Redirigiendo a Google...', 'info');
            await auth.signInWithRedirect(provider);
            return;
          }
          if (code === 'auth/unauthorized-domain') {
            throw new Error(`El dominio ${window.location.hostname} aún no está autorizado en Firebase Console → Authentication → Configuración → Dominios autorizados.`);
          }
          if (code === 'auth/popup-closed-by-user') {
            setStatus('Ventana de Google cerrada antes de terminar.', 'error');
            return;
          }
          throw popErr;
        }
      } catch (err) {
        setStatus(err && err.message ? err.message : 'No se pudo iniciar sesión con Google.', 'error');
      }
    });

    wrap.querySelector('#aulyaEmailForm').addEventListener('submit', async (e) => {
      e.preventDefault();
      setStatus('', '');
      if (!isFirebaseConfigured()) {
        setStatus('Falta configurar firebaseConfig en aulya-license-config.js.', 'error');
        return;
      }
      const email = wrap.querySelector('#aulyaEmailInput').value.trim();
      const pass = wrap.querySelector('#aulyaPassInput').value;
      try {
        setStatus('Comprobando credenciales...', 'info');
        const auth = await ensureFirebase();
        const result = await auth.signInWithEmailAndPassword(email, pass);
        await completeAuth(result.user);
      } catch (err) {
        setStatus(err && err.message ? err.message : 'Correo o contraseña incorrectos.', 'error');
      }
    });

    return wrap;
  }

  let welcomeApi = null;

  function isDemoDismissed() {
    try {
      return sessionStorage.getItem(DEMO_DISMISSED_KEY) === '1';
    } catch {
      return false;
    }
  }

  function setDemoDismissed(val) {
    try {
      if (val) sessionStorage.setItem(DEMO_DISMISSED_KEY, '1');
      else sessionStorage.removeItem(DEMO_DISMISSED_KEY);
    } catch {}
  }

  function syncWelcomeGateState() {
    const screen = document.getElementById('aulyaWelcomeScreen');
    if (!screen) return;
    const shouldShow = !isUnlocked() && !isDemoDismissed();
    document.documentElement.classList.toggle('show-welcome-gate', shouldShow);
  }

  function openWelcomeScreen(tab = 'login', reasonText = '') {
    const screen = document.getElementById('aulyaWelcomeScreen');
    if (!screen || !welcomeApi) {
      openLegacyModal(reasonText);
      return;
    }
    setDemoDismissed(false);
    welcomeApi.switchTab(tab);
    if (reasonText) welcomeApi.setStatus(reasonText, 'info');
    syncWelcomeGateState();
  }

  function openLegacyModal(reasonText) {
    const m = ensureModal();
    const reasonEl = m.querySelector('#aulyaAuthReason');
    if (reasonText) {
      reasonEl.textContent = reasonText;
      reasonEl.hidden = false;
    } else {
      reasonEl.hidden = true;
    }
    m.hidden = false;
  }

  function openAuthModal(reasonText) {
    if (document.getElementById('aulyaWelcomeScreen') && welcomeApi) {
      openWelcomeScreen('login', reasonText || '');
      return;
    }
    openLegacyModal(reasonText);
  }

  async function signOut() {
    if (firebaseAuth) {
      try { await firebaseAuth.signOut(); } catch {}
    }
    setDemoDismissed(false);
    saveLicense(null);
  }

  function renderDemoBanner() {
    const slot = document.getElementById('aulyaLicenseBannerSlot');
    if (!slot) return;
    if (cfg.demoModeEnabled === false) {
      slot.innerHTML = '';
      return;
    }

    if (isUnlocked()) {
      const school = (licenseState && licenseState.schoolName) || 'Centro autorizado';
      const planLabel = (licenseState && licenseState.plan === 'superlicencia')
        ? 'Superlicencia'
        : ((licenseState && licenseState.plan === 'vitalicia') ? 'Licencia vitalicia' : 'Licencia activa');
      const guideKey = 'aulya_pass_guide_dismissed_v1';
      let guideDismissed = false;
      try { guideDismissed = localStorage.getItem(guideKey) === '1'; } catch {}
      const todayStats = computeTodayPassSummary();

      slot.innerHTML = `
        <div class="aulya-demo-bar is-unlocked">
          <div class="aulya-demo-left">
            <span class="aulya-demo-pill">✓ ${planLabel}</span>
            <span class="aulya-demo-text">${escapeHTML(school)}</span>
            <span id="passTodaySummaryPill" class="pass-today-pill" title="Movimientos registrados hoy en este dispositivo">Hoy: <strong>${todayStats.entradas}</strong> ent. · <strong>${todayStats.salidas}</strong> sal.</span>
          </div>
          <div class="aulya-demo-actions">
            ${guideDismissed ? '<button type="button" id="aulyaShowGuideBtn" class="aulya-demo-btn-ghost">Guía rápida</button>' : ''}
            <button type="button" id="aulyaSignOutBtn" class="aulya-demo-btn-ghost">Cerrar sesión</button>
          </div>
        </div>
        ${guideDismissed ? '' : `
        <div id="passQuickGuide" class="pass-quick-guide" role="region" aria-label="Primeros pasos en recepción">
          <div class="pass-guide-head">
            <div class="pass-guide-title">
              <span class="pass-guide-badge">Primeros pasos</span>
              <strong>Pon en marcha la tablet de recepción en 3 pasos</strong>
            </div>
            <button type="button" id="passGuideDismissBtn" class="pass-guide-dismiss">Entendido, ocultar</button>
          </div>
          <div class="pass-guide-steps">
            <div class="pass-guide-step">
              <span class="pass-guide-num">1</span>
              <div>
                <strong>Configura tu centro y PIN</strong>
                <span>En <em>Ajustes</em> (arriba) añade el nombre del colegio, las clases y tu PIN de dirección.</span>
              </div>
            </div>
            <div class="pass-guide-step">
              <span class="pass-guide-num">2</span>
              <div>
                <strong>Conecta Google Drive</strong>
                <span>Pega la URL del script en <em>Ajustes → Sincronización</em> para copias automáticas en tu nube.</span>
              </div>
            </div>
            <div class="pass-guide-step">
              <span class="pass-guide-num">3</span>
              <div>
                <strong>Activa avisos en las aulas</strong>
                <span>Pulsa <em>Enlaces a aulas</em> y comparte el enlace único con el claustro para avisos al instante.</span>
              </div>
            </div>
          </div>
        </div>`}
      `;
      const btn = slot.querySelector('#aulyaSignOutBtn');
      if (btn) btn.addEventListener('click', signOut);
      const dismissBtn = slot.querySelector('#passGuideDismissBtn');
      if (dismissBtn) {
        dismissBtn.addEventListener('click', () => {
          try { localStorage.setItem(guideKey, '1'); } catch {}
          renderDemoBanner();
        });
      }
      const showGuideBtn = slot.querySelector('#aulyaShowGuideBtn');
      if (showGuideBtn) {
        showGuideBtn.addEventListener('click', () => {
          try { localStorage.removeItem(guideKey); } catch {}
          renderDemoBanner();
        });
      }
      return;
    }

    const text = typeof cfg.getDemoBannerText === 'function'
      ? cfg.getDemoBannerText()
      : (cfg.demoBannerText || 'Prueba gratuita');

    slot.innerHTML = `
      <div class="aulya-demo-bar">
        <div class="aulya-demo-left">
          <span class="aulya-demo-pill">Modo Demo</span>
          <span class="aulya-demo-text">${text}</span>
        </div>
        <div class="aulya-demo-actions">
          <button type="button" id="aulyaOpenAuthBannerBtn" class="aulya-demo-btn-primary">Activar / Entrar</button>
          <button type="button" id="aulyaOpenBuyBannerBtn" class="aulya-demo-btn-ghost">Comprar licencia</button>
        </div>
      </div>
    `;
    const btn = slot.querySelector('#aulyaOpenAuthBannerBtn');
    if (btn) btn.addEventListener('click', () => openWelcomeScreen('login', ''));
    const buyBtn = slot.querySelector('#aulyaOpenBuyBannerBtn');
    if (buyBtn) buyBtn.addEventListener('click', () => openWelcomeScreen('buy', ''));
  }

  async function signInWithGoogle(options = {}) {
    const { loginHint = '', code = '', onStatus = null } = options;
    const report = (msg, type) => { if (typeof onStatus === 'function') onStatus(msg, type); };
    if (!isFirebaseConfigured()) {
      throw new Error('Falta configurar firebaseConfig en aulya-license-config.js.');
    }
    const cleanHint = String(loginHint || '').trim().toLowerCase();
    const cleanCode = String(code || '').trim().toUpperCase();
    report(cleanHint ? `Abriendo acceso de Google para ${cleanHint}...` : 'Abriendo inicio de sesión de Google...', 'info');
    const auth = await ensureFirebase();
    const provider = new window.firebase.auth.GoogleAuthProvider();
    const params = { prompt: 'select_account' };
    if (cleanHint) params.login_hint = cleanHint;
    provider.setCustomParameters(params);
    try {
      const result = await auth.signInWithPopup(provider);
      const m = ensureModal();
      report('Verificando licencia del centro en Aulya...', 'info');
      await m._completeAuth(result.user, cleanCode);
      return getStatus();
    } catch (popErr) {
      const errCode = popErr && popErr.code ? popErr.code : '';
      if (errCode === 'auth/popup-blocked' || errCode === 'auth/operation-not-supported-in-this-environment') {
        try { sessionStorage.setItem(PENDING_CODE_KEY, cleanCode); } catch {}
        report('Redirigiendo a Google...', 'info');
        await auth.signInWithRedirect(provider);
        return null;
      }
      if (errCode === 'auth/unauthorized-domain') {
        throw new Error(`El dominio ${window.location.hostname} aún no está autorizado en Firebase Console.`);
      }
      if (errCode === 'auth/popup-closed-by-user') {
        throw new Error('Has cerrado la ventana de Google antes de completar la activación.');
      }
      throw popErr;
    }
  }

  async function signInWithEmail(email, password, options = {}) {
    const { code = '', onStatus = null } = options;
    const report = (msg, type) => { if (typeof onStatus === 'function') onStatus(msg, type); };
    if (!isFirebaseConfigured()) {
      throw new Error('Falta configurar firebaseConfig en aulya-license-config.js.');
    }
    const cleanEmail = String(email || '').trim();
    const cleanCode = String(code || '').trim().toUpperCase();
    report('Comprobando credenciales...', 'info');
    const auth = await ensureFirebase();
    const result = await auth.signInWithEmailAndPassword(cleanEmail, String(password || ''));
    const m = ensureModal();
    report('Verificando licencia del centro en Aulya...', 'info');
    await m._completeAuth(result.user, cleanCode);
    return getStatus();
  }

  async function submitLicenseRequest(data) {
    const planCode = data.planCode === 'pack_centro_anual' ? 'pack_centro_anual' : 'pass_centro_anual';
    const planLabel = planCode === 'pack_centro_anual'
      ? 'Pack Centro: Aulya Pass + Séneca Clic (59 €/curso · ahorra 29 €)'
      : 'Aulya Pass · Licencia Centro Completo (39 €/curso · oferta lanzamiento)';
    const supportEmail = cfg.contributeEmail || 'info@aulya.es';
    const reqUrl = cfg.requestLicenseUrl || 'https://aulya.es/#contacto';
    const payload = {
      app: APP_ID,
      sourceApp: APP_ID,
      planCode,
      planLabel,
      name: String(data.name || '').trim(),
      email: String(data.email || '').trim().toLowerCase(),
      schoolName: String(data.schoolName || '').trim(),
      city: String(data.city || '').trim(),
      role: String(data.role || 'Equipo Directivo'),
      phone: String(data.phone || '').trim(),
      requestedAt: new Date().toISOString()
    };

    const subject = `[Aulya Pass · ${planCode === 'pack_centro_anual' ? 'Pack 59€' : 'Centro 39€'}] Solicitud de licencia — ${payload.schoolName || payload.name}`;
    const body =
      `Solicitud de licencia Aulya Pass\n` +
      `-------------------------------------\n` +
      `Modalidad: ${planLabel}\n` +
      `Nombre: ${payload.name}\n` +
      `Correo: ${payload.email}\n` +
      `Centro: ${payload.schoolName} (${payload.city})\n` +
      `Perfil: ${payload.role}\n` +
      `Teléfono: ${payload.phone || 'No indicado'}\n`;
    const mailtoHref = `mailto:${supportEmail}?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(body)}`;

    try {
      if (!isBackendConfigured()) throw new Error('NO_BACKEND');
      const base = String(cfg.backendUrl || '').replace(/\/+$/, '');
      const ep = cfg.requestLicenseEndpoint || '/api/suite/request-license';
      const res = await fetch(`${base}${ep}`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(payload)
      });
      if (res.ok) {
        return { ok: true, via: 'backend', payload, supportEmail, mailtoHref, reqUrl };
      }
      throw new Error(`HTTP_${res.status}`);
    } catch {
      return { ok: false, via: 'mailto', payload, supportEmail, mailtoHref, reqUrl };
    }
  }

  function escapeHTML(str) {
    return String(str || '').replace(/[&<>"']/g, (ch) => ({
      '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
    }[ch]));
  }

  function initWelcomeGate() {
    const screen = document.getElementById('aulyaWelcomeScreen');
    if (!screen) return;

    const tabLogin = document.getElementById('wTabLogin');
    const tabBuy = document.getElementById('wTabBuy');
    const paneLogin = document.getElementById('wPaneLogin');
    const paneBuy = document.getElementById('wPaneBuy');
    const jumpToBuyBtn = document.getElementById('wJumpToBuyBtn');

    const emailForm = document.getElementById('wEmailForm');
    const emailInput = document.getElementById('wEmailInput');
    const passWrap = document.getElementById('wPassWrap');
    const passInput = document.getElementById('wPassInput');
    const codeWrap = document.getElementById('wCodeWrap');
    const codeInput = document.getElementById('wCodeInput');
    const togglePassBtn = document.getElementById('wTogglePassBtn');
    const toggleCodeBtn = document.getElementById('wToggleCodeBtn');
    const submitLoginBtn = document.getElementById('wSubmitLoginBtn');
    const googleDirectBtn = document.getElementById('wGoogleDirectBtn');
    const tryDemoBtn = document.getElementById('wTryDemoBtn');
    const authStatus = document.getElementById('wAuthStatus');

    const planCards = Array.from(screen.querySelectorAll('.w-plan-card'));
    const buyForm = document.getElementById('wBuyForm');
    const buyEmailInput = document.getElementById('wBuyEmail');
    const buySubmitBtn = document.getElementById('wBuySubmitBtn');
    const buySuccess = document.getElementById('wBuySuccess');

    function setWelcomeStatus(msg, type) {
      if (!authStatus) return;
      if (!msg) {
        authStatus.textContent = '';
        authStatus.className = 'w-status hidden';
        return;
      }
      authStatus.textContent = msg;
      authStatus.className = 'w-status ' + (type === 'error' ? 'is-error' : 'is-info');
    }

    function switchTab(tab) {
      const isBuy = tab === 'buy';
      if (tabLogin) {
        tabLogin.classList.toggle('is-active', !isBuy);
        tabLogin.setAttribute('aria-selected', String(!isBuy));
      }
      if (tabBuy) {
        tabBuy.classList.toggle('is-active', isBuy);
        tabBuy.setAttribute('aria-selected', String(isBuy));
      }
      if (paneLogin) paneLogin.classList.toggle('hidden', isBuy);
      if (paneBuy) paneBuy.classList.toggle('hidden', !isBuy);
      setWelcomeStatus('', '');
      if (isBuy && buyEmailInput && !buyEmailInput.value && emailInput && emailInput.value.trim()) {
        buyEmailInput.value = emailInput.value.trim();
      }
    }

    welcomeApi = { switchTab, setStatus: setWelcomeStatus };

    if (tabLogin) tabLogin.addEventListener('click', () => switchTab('login'));
    if (tabBuy) tabBuy.addEventListener('click', () => switchTab('buy'));
    if (jumpToBuyBtn) jumpToBuyBtn.addEventListener('click', () => switchTab('buy'));

    if (togglePassBtn && passWrap) {
      togglePassBtn.addEventListener('click', () => {
        const willShow = passWrap.classList.contains('hidden');
        passWrap.classList.toggle('hidden', !willShow);
        togglePassBtn.textContent = willShow ? 'Usar acceso rápido con Google' : 'Entrar con contraseña';
        if (willShow && passInput) passInput.focus();
      });
    }

    if (toggleCodeBtn && codeWrap) {
      toggleCodeBtn.addEventListener('click', () => {
        const willShow = codeWrap.classList.contains('hidden');
        codeWrap.classList.toggle('hidden', !willShow);
        toggleCodeBtn.textContent = willShow ? 'Ocultar código' : 'Tengo un código de centro';
        if (willShow && codeInput) codeInput.focus();
      });
    }

    if (tryDemoBtn) {
      tryDemoBtn.addEventListener('click', () => {
        setDemoDismissed(true);
        syncWelcomeGateState();
      });
    }

    async function runLogin(mode) {
      const email = (emailInput ? emailInput.value : '').trim();
      const code = (codeInput ? codeInput.value : '').trim().toUpperCase();
      const usingPass = mode === 'form' && passWrap && !passWrap.classList.contains('hidden') && passInput && passInput.value;

      if (submitLoginBtn) submitLoginBtn.disabled = true;
      if (googleDirectBtn) googleDirectBtn.disabled = true;
      try {
        if (usingPass) {
          await signInWithEmail(email, passInput.value, {
            code,
            onStatus: (m, t) => setWelcomeStatus(m, t)
          });
        } else {
          await signInWithGoogle({
            loginHint: email,
            code,
            onStatus: (m, t) => setWelcomeStatus(m, t)
          });
        }
      } catch (err) {
        setWelcomeStatus(err && err.message ? err.message : 'No se pudo completar el acceso.', 'error');
      } finally {
        if (submitLoginBtn) submitLoginBtn.disabled = false;
        if (googleDirectBtn) googleDirectBtn.disabled = false;
      }
    }

    if (emailForm) {
      emailForm.addEventListener('submit', (e) => {
        e.preventDefault();
        runLogin('form');
      });
    }

    if (googleDirectBtn) {
      googleDirectBtn.addEventListener('click', () => runLogin('google'));
    }

    planCards.forEach((card) => {
      card.addEventListener('click', () => {
        planCards.forEach((c) => c.classList.remove('is-selected'));
        card.classList.add('is-selected');
        const radio = card.querySelector('input[type="radio"]');
        if (radio) radio.checked = true;
      });
    });

    const buyStripeBtn = document.getElementById('wBuyStripeBtn');
    const buyStripeStatus = document.getElementById('wBuyStripeStatus');
    function setBuyStripeStatus(msg, type) {
      if (!buyStripeStatus) return;
      if (!msg) {
        buyStripeStatus.textContent = '';
        buyStripeStatus.className = 'w-status hidden';
        return;
      }
      buyStripeStatus.textContent = msg;
      buyStripeStatus.className = 'w-status ' + (type === 'error' ? 'is-error' : 'is-info');
    }

    if (buyStripeBtn) {
      buyStripeBtn.addEventListener('click', async () => {
        setBuyStripeStatus('', '');
        const emailEl = document.getElementById('wBuyEmail');
        const schoolEl = document.getElementById('wBuySchool');
        const nameEl = document.getElementById('wBuyName');
        const emailVal = (emailEl ? emailEl.value : '').trim();
        if (!emailVal || !emailVal.includes('@')) {
          setBuyStripeStatus('Introduce primero el correo @g.educaand.es del centro para enviarte el código al instante tras el pago.', 'error');
          if (emailEl) emailEl.focus();
          return;
        }
        const checked = screen.querySelector('input[name="wPlan"]:checked');
        const planCode = checked ? checked.value : 'pass_centro_anual';
        const stripePlan = planCode === 'pack_centro_anual' ? 'pack_pass_seneca' : 'pass_centro';
        const base = String(cfg.backendUrl || '').replace(/\/+$/, '');
        buyStripeBtn.disabled = true;
        setBuyStripeStatus('Conectando con pasarela segura Stripe…', 'info');
        try {
          const res = await fetch(`${base}/api/stripe/create-checkout`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              planCode: stripePlan,
              email: emailVal.toLowerCase(),
              schoolName: (schoolEl ? schoolEl.value : '').trim(),
              name: (nameEl ? nameEl.value : '').trim(),
              successUrl: `${window.location.origin}${window.location.pathname}?pago=ok`,
              cancelUrl: `${window.location.origin}${window.location.pathname}?pago=cancelado`
            })
          });
          const json = await res.json().catch(() => ({}));
          if (res.ok && json && json.url) {
            window.location.href = json.url;
            return;
          }
          setBuyStripeStatus('El pago instantáneo con tarjeta se está activando. Pulsa «Solicitar factura / transferencia» debajo y te enviaremos el código hoy mismo.', 'error');
        } catch {
          setBuyStripeStatus('No se pudo conectar con Stripe. Puedes solicitar factura/transferencia aquí debajo.', 'error');
        } finally {
          buyStripeBtn.disabled = false;
        }
      });
    }

    // Handle return from Stripe Checkout (?pago=ok or ?pago=cancelado)
    try {
      const qs = new URLSearchParams(window.location.search);
      const pago = qs.get('pago');
      if (pago === 'ok') {
        setDemoDismissed(false);
        switchTab('login');
        if (codeWrap) codeWrap.classList.remove('hidden');
        if (toggleCodeBtn) toggleCodeBtn.textContent = 'Ocultar código';
        setWelcomeStatus('✓ ¡Pago completado con éxito! Revisa tu correo: te hemos enviado tu código de centro. Pégalo arriba y entra con tu cuenta @g.educaand.es.', 'info');
        if (codeInput) codeInput.focus();
        qs.delete('pago');
        const cleanUrl = window.location.pathname + (qs.toString() ? '?' + qs.toString() : '') + window.location.hash;
        window.history.replaceState({}, '', cleanUrl);
      } else if (pago === 'cancelado') {
        setDemoDismissed(false);
        switchTab('buy');
        setBuyStripeStatus('Pago cancelado. Puedes reintentarlo o solicitar factura/transferencia para tu centro.', 'info');
        qs.delete('pago');
        const cleanUrl = window.location.pathname + (qs.toString() ? '?' + qs.toString() : '') + window.location.hash;
        window.history.replaceState({}, '', cleanUrl);
      }
    } catch {}

    if (buyForm) {
      buyForm.addEventListener('submit', async (e) => {
        e.preventDefault();
        setBuyStripeStatus('', '');
        const checked = screen.querySelector('input[name="wPlan"]:checked');
        const planCode = checked ? checked.value : 'pass_centro_anual';
        if (buySubmitBtn) buySubmitBtn.disabled = true;
        try {
          const res = await submitLicenseRequest({
            planCode,
            name: document.getElementById('wBuyName').value,
            email: document.getElementById('wBuyEmail').value,
            schoolName: document.getElementById('wBuySchool').value,
            city: document.getElementById('wBuyCity').value,
            role: document.getElementById('wBuyRole').value,
            phone: document.getElementById('wBuyPhone').value
          });
          buyForm.classList.add('hidden');
          if (buySuccess) {
            if (res.ok) {
              buySuccess.innerHTML = `
                <strong>✓ ¡Solicitud registrada correctamente!</strong>
                <span>Hemos recibido tu solicitud para <b>${escapeHTML(res.payload.schoolName)}</b>. Te enviaremos el código de activación del centro a <b>${escapeHTML(res.payload.email)}</b>.</span>
                <button type="button" id="wSuccessHaveCodeBtn" class="w-buy-banner-btn" style="align-self:flex-start;">Ya tengo mi código →</button>
              `;
            } else {
              buySuccess.innerHTML = `
                <strong>Tu solicitud de licencia está lista</strong>
                <span>Envíala en un clic desde tu correo para recibir tu código de activación cuanto antes en <b>${escapeHTML(res.payload.email)}</b>.</span>
                <div style="display:flex;flex-wrap:wrap;gap:8px;align-items:center;">
                  <a href="${res.mailtoHref}" class="w-buy-banner-btn" style="text-decoration:none;display:inline-flex;align-items:center;">Enviar por correo (${escapeHTML(res.supportEmail)})</a>
                  <button type="button" id="wSuccessHaveCodeBtn" class="w-text-link">Ya tengo código</button>
                </div>
              `;
            }
            buySuccess.classList.remove('hidden');
            const backBtn = document.getElementById('wSuccessHaveCodeBtn');
            if (backBtn) {
              backBtn.addEventListener('click', () => {
                buySuccess.classList.add('hidden');
                buyForm.classList.remove('hidden');
                switchTab('login');
                if (codeWrap) codeWrap.classList.remove('hidden');
                if (codeInput) codeInput.focus();
              });
            }
          }
        } finally {
          if (buySubmitBtn) buySubmitBtn.disabled = false;
        }
      });
    }
  }

  async function silentVerifyTabletIfNeeded() {
    if (!isBackendConfigured() || !licenseState || !licenseState.tabletToken) return;
    try {
      const base = String(cfg.backendUrl || '').replace(/\/+$/, '');
      const res = await fetch(`${base}/api/suite/verify-tablet`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ app: APP_ID, tabletToken: licenseState.tabletToken })
      });
      if (res.status === 401 || res.status === 403) {
        saveLicense(null);
      }
    } catch {}
  }

  async function bootFirebaseAndRedirect() {
    if (!isFirebaseConfigured()) return;
    try {
      const auth = await ensureFirebase();
      const res = await auth.getRedirectResult();
      if (res && res.user) {
        let pendingCode = '';
        try {
          pendingCode = sessionStorage.getItem(PENDING_CODE_KEY) || '';
          sessionStorage.removeItem(PENDING_CODE_KEY);
        } catch {}
        const m = ensureModal();
        try {
          await m._completeAuth(res.user, pendingCode);
        } catch (err) {
          if (welcomeApi) {
            openWelcomeScreen('login', '');
            welcomeApi.setStatus(err && err.message ? err.message : 'No se pudo verificar la licencia.', 'error');
          } else {
            m.hidden = false;
            m._setStatus(err && err.message ? err.message : 'No se pudo verificar la licencia.', 'error');
          }
        }
      }
    } catch {}
  }

  window.AulyaLicense = {
    isUnlocked,
    isConfigured: () => isFirebaseConfigured() && isBackendConfigured(),
    getStatus,
    openAuthModal,
    openWelcomeScreen,
    signInWithGoogle,
    signInWithEmail,
    submitLicenseRequest,
    signOut,
    refreshBanner: renderDemoBanner,
    onChange(fn) {
      listeners.add(fn);
      return () => listeners.delete(fn);
    }
  };

  function trackVisitOnce() {
    if (!isBackendConfigured()) return;
    if (location.protocol !== 'https:' && location.protocol !== 'http:') return;
    const key = `aulya_visit_tracked_${APP_ID}`;
    try {
      if (sessionStorage.getItem(key) === '1') return;
      sessionStorage.setItem(key, '1');
    } catch {}
    const base = String(cfg.backendUrl || '').replace(/\/+$/, '');
    fetch(`${base}/api/suite/track-visit`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ app: APP_ID }),
      keepalive: true
    }).catch(() => {});
  }

  function computeTodayPassSummary() {
    let entradas = 0;
    let salidas = 0;
    try {
      const now = new Date();
      const y = now.getFullYear();
      const m = String(now.getMonth() + 1).padStart(2, '0');
      const d = String(now.getDate()).padStart(2, '0');
      const today = `${y}-${m}-${d}`;
      const raw = localStorage.getItem('ces_records_v1');
      const list = raw ? JSON.parse(raw) : [];
      if (Array.isArray(list)) {
        list.forEach((r) => {
          if (r && r.date === today) {
            if (String(r.type || '').toLowerCase() === 'salida') salidas++;
            else entradas++;
          }
        });
      }
    } catch {}
    return { entradas, salidas };
  }

  function refreshTodaySummaryPill() {
    const el = document.getElementById('passTodaySummaryPill');
    if (!el) return;
    const stats = computeTodayPassSummary();
    el.innerHTML = `Hoy: <strong>${stats.entradas}</strong> ent. · <strong>${stats.salidas}</strong> sal.`;
  }

  function initPassReceptionEnhancements() {
    // 1. Live Offline / Online Reassurance Banner
    const offlineBanner = document.getElementById('passOfflineBanner');
    let onlineFlashTimer = null;
    function syncOnlineBanner(justReconnected) {
      if (!offlineBanner) return;
      clearTimeout(onlineFlashTimer);
      if (!navigator.onLine) {
        offlineBanner.className = 'pass-offline-banner is-offline';
        offlineBanner.textContent = '⚠ Sin conexión a Internet — Los registros siguen funcionando y se guardan seguros en este dispositivo.';
        offlineBanner.hidden = false;
      } else if (justReconnected) {
        offlineBanner.className = 'pass-offline-banner is-online';
        offlineBanner.textContent = '✓ Conexión recuperada · Listo para sincronizar con Google Drive.';
        offlineBanner.hidden = false;
        onlineFlashTimer = setTimeout(() => { offlineBanner.hidden = true; }, 3500);
      } else {
        offlineBanner.hidden = true;
      }
    }
    syncOnlineBanner(false);
    window.addEventListener('offline', () => syncOnlineBanner(false));
    window.addEventListener('online', () => syncOnlineBanner(true));

    // 2. Fullscreen / Kiosk Toggle for Reception Tablets & Interactive Panels
    const fsBtn = document.getElementById('btnToggleFullscreen');
    const fsEnter = document.getElementById('fsIconEnter');
    const fsExit = document.getElementById('fsIconExit');
    const canFs = Boolean(document.fullscreenEnabled && document.documentElement.requestFullscreen);
    if (fsBtn && canFs) {
      fsBtn.hidden = false;
      const syncFsIcons = () => {
        const active = Boolean(document.fullscreenElement);
        if (fsEnter) fsEnter.hidden = active;
        if (fsExit) fsExit.hidden = !active;
        fsBtn.title = active ? 'Salir de pantalla completa' : 'Pantalla completa (modo kiosco)';
      };
      fsBtn.addEventListener('click', () => {
        if (document.fullscreenElement) {
          document.exitFullscreen().catch(() => {});
        } else {
          document.documentElement.requestFullscreen().catch(() => {});
        }
      });
      document.addEventListener('fullscreenchange', syncFsIcons);
      syncFsIcons();
    }

    // 3. Keep Today Summary Pill Live-Synced whenever app.js updates #todayCountBadge
    const badge = document.getElementById('todayCountBadge');
    if (badge && typeof MutationObserver !== 'undefined') {
      const obs = new MutationObserver(() => refreshTodaySummaryPill());
      obs.observe(badge, { childList: true, characterData: true, subtree: true });
    }
    window.addEventListener('storage', (e) => {
      if (e.key === 'ces_records_v1') refreshTodaySummaryPill();
    });
  }

  function registerOfflineServiceWorker() {
    if (!('serviceWorker' in navigator)) return;
    if (location.protocol !== 'https:' && location.hostname !== 'localhost' && location.hostname !== '127.0.0.1') return;
    window.addEventListener('load', () => {
      navigator.serviceWorker.register('./sw.js', { updateViaCache: 'none' })
        .then((reg) => reg.update().catch(() => {}))
        .catch(() => {});
    });
  }

  function start() {
    initWelcomeGate();
    renderDemoBanner();
    syncWelcomeGateState();
    silentVerifyTabletIfNeeded();
    bootFirebaseAndRedirect();
    trackVisitOnce();
    initPassReceptionEnhancements();
    registerOfflineServiceWorker();
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', start);
  } else {
    start();
  }
})();
