/* Settings for the Sydney Fireworks time clock. Same Firebase project and logins as the
   warehouse clock; this clock keeps its data in its own collections (fw_workers, fw_shifts,
   fw_photos, fw_roster, fw_config), so the two never mix. These settings are not secret:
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
  // Start of every collection name for this clock
  collectionPrefix: "fw_"
};
