/* ============================================================
   MUTQIN v3 — KONFIGURASI FIREBASE (project: mutqin-v2-3ddad)
   File ini dipakai bersama oleh index.html dan migrasi.html.
   Urutan pemuatan: firebase-app-compat.js -> firebase-auth-compat.js
   -> firebase-database-compat.js -> config.js -> auth.js -> app.js
   ============================================================ */

window.MUTQIN_CONFIG = {
    VERSI: '3.0',
    ROOT: 'mutqin_v2', // seluruh node data aplikasi berada di bawah root ini
    firebaseConfig: {
        apiKey: "AIzaSyCMIINjHMGEpQEDhvzFf2Y7dY-c1ZnfLl4",
        authDomain: "mutqin-v2-3ddad.firebaseapp.com",
        databaseURL: "https://mutqin-v2-3ddad-default-rtdb.asia-southeast1.firebasedatabase.app",
        projectId: "mutqin-v2-3ddad",
        storageBucket: "mutqin-v2-3ddad.firebasestorage.app",
        messagingSenderId: "330062872334",
        appId: "1:330062872334:web:7e72007922361e1adea15f"
        // measurementId sengaja tidak dipakai: tanpa Analytics aplikasi lebih ringan & hemat kuota.
    }
};

// Catatan: pemilihan antara Firebase asli dan mode uji offline (index.html?uji=stub)
// dilakukan di index.html SEBELUM file ini dimuat, agar urutannya dijamin.

// Inisialisasi Firebase (SDK compat) — di mode uji, firebase sudah diganti stub
try {
    firebase.initializeApp(window.MUTQIN_CONFIG.firebaseConfig);
} catch (e) {
    // Firebase sudah pernah diinisialisasi di halaman yang sama — aman diabaikan.
}
window.mutqinDb = firebase.database();
