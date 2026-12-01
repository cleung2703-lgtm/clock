/* Settings for this time clock (from the Firebase console). These are not secret:
   the database is protected by the security rules in Firebase. */
window.CLOCK_CONFIG = {
  firebase: {
    apiKey: "AIzaSyC4kAioIWLzOMQpSGPI9ri7Dp0bqIAaJiE",
    authDomain: "starlight-clock.firebaseapp.com",
    projectId: "starlight-clock",
    storageBucket: "starlight-clock.firebasestorage.app",
    messagingSenderId: "1056603924675",
    appId: "1:1056603924675:web:118cb913a647206e199a76"
  },
  // Logins that open straight into the manager screen (no PIN needed)
  managers: ["chelsea@sydneyfireworks.com.au", "c.leung2703@gmail.com"],
  // These workers pick a shift type when they clock on (names as on the clock screen)
  shiftTypeWorkers: ["Adam El Eche", "Hamza Sari"],
  shiftTypes: ["Warehouse", "Production"]
};
