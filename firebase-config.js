// Konfigurasi Firebase untuk @doelPro Studio & Super Admin
// Ganti seluruh nilai "ISI_..." dengan config dari Firebase Console -> Project Settings -> Web App.
// Selama masih berisi "ISI_...", aplikasi otomatis berjalan dalam Mode Pratinjau Lokal (bisa langsung coba UI Login/Sign Up).
window.DOELPRO_FIREBASE_CONFIG = {
  apiKey: "ISI_API_KEY_FIREBASE",
  authDomain: "ISI_PROJECT_ID.firebaseapp.com",
  databaseURL: "https://ISI_PROJECT_ID-default-rtdb.asia-southeast1.firebasedatabase.app",
  projectId: "ISI_PROJECT_ID",
  storageBucket: "ISI_PROJECT_ID.firebasestorage.app",
  messagingSenderId: "ISI_SENDER_ID",
  appId: "ISI_APP_ID"
};

window.DOELPRO_PROVIDER = {
  brand: "@doelcraft",
  whatsapp: "081298352951",
  whatsappIntl: "6281298352951"
};
