/* ==========================================================================
   Aulya Pass · Configuración de Autenticación Firebase y Licencia de Centro
   © 2026 Rafael Sánchez Guzmán. Todos los derechos reservados.

   INSTRUCCIONES RÁPIDAS:
   1. Pega aquí la configuración web pública de tu proyecto Firebase
      (la misma que usas en app.aulya.es).
   2. Añade "pass.aulya.es" en Firebase Console -> Authentication ->
      Settings -> Authorized domains.
   3. Indica la URL de tu backend Express en Google Cloud Run.
   ========================================================================== */
window.AULYA_LICENSE_CONFIG = {
  appId: 'pass',
  appName: 'Aulya Pass',
  iconUrl: './icons/icon-192.png',
  demoModeEnabled: true,
  demoMaxRecords: 5,
  demoBannerText: 'Hasta 5 registros locales de prueba (Drive y Excel requieren licencia de centro)',
  demoModalHeadline: 'Activa Aulya Pass en esta tablet',
  demoModalSubtitle: 'Solo la dirección activa la tablet una vez con su cuenta @g.educaand.es y el código del centro. Las familias nunca tienen que iniciar sesión.',
  firebaseConfig: {
    apiKey: '',
    authDomain: '',
    projectId: '',
    storageBucket: '',
    messagingSenderId: '',
    appId: ''
  },
  backendUrl: '', // Ej: 'https://api.aulya.es' o 'https://tu-servicio.run.app'
  verifyEndpoint: '/api/suite/verify-access',
  requestLicenseUrl: 'https://aulya.es/#contacto'
};
