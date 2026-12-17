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

  let firebaseAuth = null;
  let firebaseLoadedPromise = null;
  const listeners = new Set();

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
    listeners.forEach((fn) => {
      try { fn(getStatus()); } catch {}
    });
  }

  function getStatus() {
    return {
      unlocked: isUnlocked(),
      configured: isFirebaseConfigured() && isBackendConfigured(),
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
      setStatus(`Conectado como ${user.email || 'usuario'}. Verificando licencia en Aulya...`, 'info');
      const idToken = await user.getIdToken(true);
      const code = overrideCode !== undefined ? overrideCode : codeInput.value;
      const verified = await verifyWithCloudRun(idToken, code, user.email);
      saveLicense({
        allowed: true,
        email: user.email || '',
        schoolName: verified.schoolName || 'Centro autorizado',
        plan: verified.plan || 'licencia',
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
        setStatus('Abriendo inicio de sesión de Google (@g.educaand.es)...', 'info');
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
            setStatus('Redirigiendo a Google (@g.educaand.es)...', 'info');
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

  function openAuthModal(reasonText) {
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

  async function signOut() {
    if (firebaseAuth) {
      try { await firebaseAuth.signOut(); } catch {}
    }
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
      const planLabel = (licenseState && licenseState.plan === 'vitalicia') ? 'Licencia vitalicia' : 'Licencia activa';
      slot.innerHTML = `
        <div class="aulya-demo-bar is-unlocked">
          <div class="aulya-demo-left">
            <span class="aulya-demo-pill">✓ ${planLabel}</span>
            <span class="aulya-demo-text">${school}</span>
          </div>
          <div class="aulya-demo-actions">
            <button type="button" id="aulyaSignOutBtn" class="aulya-demo-btn-ghost">Cerrar sesión</button>
          </div>
        </div>
      `;
      const btn = slot.querySelector('#aulyaSignOutBtn');
      if (btn) btn.addEventListener('click', signOut);
      return;
    }

    const reqUrl = cfg.requestLicenseUrl || 'https://aulya.es/#contacto';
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
          <button type="button" id="aulyaOpenAuthBannerBtn" class="aulya-demo-btn-primary">Acceder / Código</button>
          <a href="${reqUrl}" target="_blank" rel="noopener noreferrer" class="aulya-demo-btn-ghost">Solicitar licencia</a>
        </div>
      </div>
    `;
    const btn = slot.querySelector('#aulyaOpenAuthBannerBtn');
    if (btn) btn.addEventListener('click', () => openAuthModal(''));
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
        m.hidden = false;
        try {
          await m._completeAuth(res.user, pendingCode);
        } catch (err) {
          m._setStatus(err && err.message ? err.message : 'No se pudo verificar la licencia.', 'error');
        }
      }
    } catch {}
  }

  window.AulyaLicense = {
    isUnlocked,
    isConfigured: () => isFirebaseConfigured() && isBackendConfigured(),
    getStatus,
    openAuthModal,
    signOut,
    refreshBanner: renderDemoBanner,
    onChange(fn) {
      listeners.add(fn);
      return () => listeners.delete(fn);
    }
  };

  function start() {
    renderDemoBanner();
    silentVerifyTabletIfNeeded();
    bootFirebaseAndRedirect();
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', start);
  } else {
    start();
  }
})();
