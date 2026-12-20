/* ==========================================================================
   Aulya Pass · Configuración de Autenticación Firebase y Licencia de Centro
   © 2026 Rafael Sánchez Guzmán. Todos los derechos reservados.
   ========================================================================== */
window.AULYA_LICENSE_CONFIG = {
  appId: 'pass',
  appName: 'Aulya Pass',
  iconUrl: './icons/icon-192.png?v=3',
  demoModeEnabled: true,
  demoMaxRecords: 5,
  allowedTrialDomains: ['g.educaand.es'],
  superLicenseEmails: ['rafita.sg83@gmail.com'],
  demoBannerText: 'Hasta 5 registros locales de prueba (Drive y Excel requieren licencia de centro)',
  demoModalHeadline: 'Activa Aulya Pass en esta tablet',
  demoModalSubtitle: 'Solo la dirección activa la tablet una vez con su cuenta @g.educaand.es y el código del centro. Las familias nunca tienen que iniciar sesión.',
  firebaseConfig: {
    apiKey: 'AIzaSyBTXFRS3GKCYjlvCU2SjVcSpj8StiU0azQ',
    authDomain: 'gen-lang-client-0691891216.firebaseapp.com',
    projectId: 'gen-lang-client-0691891216',
    storageBucket: 'gen-lang-client-0691891216.firebasestorage.app',
    messagingSenderId: '262383573438',
    appId: '1:262383573438:web:e443146d9e03f55fc381ef'
  },
  backendUrl: 'https://app.aulya.es',
  verifyEndpoint: '/api/suite/verify-access',
  requestLicenseEndpoint: '/api/suite/request-license',
  requestLicenseUrl: 'https://aulya.es/#contacto',
  contributeEmail: 'info@aulya.es'
};
