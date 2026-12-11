/* ============================================================
   MUTQIN v3 — MODUL AUTENTIKASI (MutqinAuthModule)
   - Sesi anonim Firebase (signInAnonymously) untuk identitas perangkat.
   - PIN/password TIDAK disimpan terbaca: hanya hash SHA-256 berpepper
     di node tersembunyi (rules .read = false).
   - Login = bukti-tahu-PIN lewat penulisan terkontrol ke uidToUser/<uid>.
     Rules Firebase membandingkan hash yang dikirim dengan hash tersimpan,
     jadi PIN yang salah otomatis DITOLAK server (PERMISSION_DENIED).
   API publik (dipakai juga halaman HTML lain):
     ensureAuthSession, uidAktif, dbRef, readOnce, setNode, updateNode,
     updateMulti, pushNode, removeNode, hashPin, MutqinAuthModule
   ============================================================ */

(function () {
    'use strict';

    const db = window.mutqinDb || firebase.database();
    const ROOT = (window.MUTQIN_CONFIG && window.MUTQIN_CONFIG.ROOT) || 'mutqin_v2';

    let janjiSesi = null;   // promise sign-in anonim (sekali per halaman)
    let uidSaatIni = null;  // uid anonim perangkat ini

    // ---------- Sesi anonim ----------
    function ensureAuthSession() {
        if (janjiSesi) return janjiSesi;
        janjiSesi = firebase.auth().signInAnonymously()
            .then((cred) => { uidSaatIni = cred.user.uid; return uidSaatIni; })
            .catch((err) => { janjiSesi = null; throw err; });
        return janjiSesi;
    }

    function uidAktif() { return uidSaatIni; }

    // ---------- Helper database (path otomatis di bawah ROOT) ----------
    function bersihPath(path) {
        return String(path === undefined || path === null ? '' : path).replace(/^\/+|\/+$/g, '');
    }
    function dbRef(path) { return db.ref(ROOT + '/' + bersihPath(path)); }

    function readOnce(path) { return dbRef(path).once('value').then((snap) => snap.val()); }
    function setNode(path, nilai) { return dbRef(path).set(nilai); }
    function updateNode(path, obj) { return dbRef(path).update(obj); }
    // Tulis banyak path sekaligus secara atomik (hemat kuota & bebas tabrakan)
    function updateMulti(obj) { return db.ref(ROOT).update(obj); }
    function pushNode(path, nilai) { return dbRef(path).push(nilai); }
    function removeNode(path) { return dbRef(path).remove(); }

    // ---------- Hash PIN (SHA-256 + pepper tetap) ----------
    // Deterministik tanpa salt supaya rules bisa membandingkan langsung.
    // Node hash tidak pernah bisa dibaca klien (rules .read = false).
    function hashPinJsMurni(pesan) {
        // Fallback SHA-256 murni bila crypto.subtle tidak tersedia (mis. file://)
        function rotr(x, n) { return (x >>> n) | (x << (32 - n)); }
        const k = [
            0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
            0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
            0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
            0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
            0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
            0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
            0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
            0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2
        ];
        function utf8(str) {
            const bytes = [];
            for (let i = 0; i < str.length; i++) {
                let c = str.charCodeAt(i);
                if (c < 0x80) bytes.push(c);
                else if (c < 0x800) { bytes.push(0xc0 | (c >> 6), 0x80 | (c & 0x3f)); }
                else if (c < 0xd800 || c >= 0xe000) { bytes.push(0xe0 | (c >> 12), 0x80 | ((c >> 6) & 0x3f), 0x80 | (c & 0x3f)); }
                else { // surrogate pair
                    i++;
                    const c2 = str.charCodeAt(i);
                    c = 0x10000 + ((c - 0xd800) << 10) + (c2 - 0xdc00);
                    bytes.push(0xf0 | (c >> 18), 0x80 | ((c >> 12) & 0x3f), 0x80 | ((c >> 6) & 0x3f), 0x80 | (c & 0x3f));
                }
            }
            return bytes;
        }
        const bytes = utf8(pesan);
        const bitLen = bytes.length * 8;
        bytes.push(0x80);
        while (bytes.length % 64 !== 56) bytes.push(0);
        for (let i = 7; i >= 0; i--) bytes.push(Math.floor(bitLen / Math.pow(2, i * 8)) & 0xff);
        let h = [0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a, 0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19];
        const w = new Array(64);
        for (let blok = 0; blok < bytes.length; blok += 64) {
            for (let t = 0; t < 16; t++) {
                w[t] = (bytes[blok + t * 4] << 24) | (bytes[blok + t * 4 + 1] << 16) | (bytes[blok + t * 4 + 2] << 8) | bytes[blok + t * 4 + 3];
            }
            for (let t = 16; t < 64; t++) {
                const s0 = rotr(w[t - 15], 7) ^ rotr(w[t - 15], 18) ^ (w[t - 15] >>> 3);
                const s1 = rotr(w[t - 2], 17) ^ rotr(w[t - 2], 19) ^ (w[t - 2] >>> 10);
                w[t] = (w[t - 16] + s0 + w[t - 7] + s1) | 0;
            }
            let [a, b, c, d, e, f, g, hh] = h;
            for (let t = 0; t < 64; t++) {
                const S1 = rotr(e, 6) ^ rotr(e, 11) ^ rotr(e, 25);
                const ch = (e & f) ^ (~e & g);
                const temp1 = (hh + S1 + ch + k[t] + w[t]) | 0;
                const S0 = rotr(a, 2) ^ rotr(a, 13) ^ rotr(a, 22);
                const maj = (a & b) ^ (a & c) ^ (b & c);
                const temp2 = (S0 + maj) | 0;
                hh = g; g = f; f = e; e = (d + temp1) | 0; d = c; c = b; b = a; a = (temp1 + temp2) | 0;
            }
            h = [(h[0] + a) | 0, (h[1] + b) | 0, (h[2] + c) | 0, (h[3] + d) | 0, (h[4] + e) | 0, (h[5] + f) | 0, (h[6] + g) | 0, (h[7] + hh) | 0];
        }
        return h.map((x) => ('00000000' + (x >>> 0).toString(16)).slice(-8)).join('');
    }

    function hashPin(pin) {
        const pesan = 'mutqin-v2:' + String(pin === undefined || pin === null ? '' : pin);
        if (window.crypto && window.crypto.subtle && window.isSecureContext) {
            return window.crypto.subtle.digest('SHA-256', new TextEncoder().encode(pesan))
                .then((buf) => Array.prototype.map.call(new Uint8Array(buf), (b) => ('0' + b.toString(16)).slice(-2)).join(''))
                .catch(() => hashPinJsMurni(pesan));
        }
        return Promise.resolve(hashPinJsMurni(pesan));
    }

    // ---------- Login = bukti tahu PIN ----------
    // Menulis binding peran ke uidToUser/<uid>; rules memvalidasi hash.
    // Gagal (PIN salah) => promise ditolak PERMISSION_DENIED.
    function masukDenganBukti(peran, id, pin) {
        return ensureAuthSession().then(() => hashPin(pin)).then((hash) => {
            const kunci = String(id === undefined || id === null ? '' : id).replace(/[.$#\[\]\/]/g, '');
            if (!kunci) return Promise.reject(new Error('ID kosong'));
            if (peran === 'admin') {
                return updateNode('uidToUser/' + uidSaatIni, { role: 'admin', id: 'admin', hash: hash, waktu: Date.now() });
            }
            return updateNode('uidToUser/' + uidSaatIni, { role: peran, id: kunci, hash: hash, waktu: Date.now() })
                .then(() => ({ role: peran, id: kunci }));
        }).then((hasil) => (hasil && hasil.role ? hasil : { role: peran, id: peran === 'admin' ? 'admin' : id }));
    }

    // Hapus binding saat keluar (mencabut "sesi" peran di perangkat ini)
    function hapusBuktiSesi() {
        if (!uidSaatIni) return Promise.resolve();
        return dbRef('uidToUser/' + uidSaatIni).remove().catch(() => { /* izin/koneksi — abaikan */ });
    }

    // ---------- Ekspor ----------
    window.MutqinAuthModule = {
        ensureAuthSession: ensureAuthSession,
        uidAktif: uidAktif,
        dbRef: dbRef,
        readOnce: readOnce,
        setNode: setNode,
        updateNode: updateNode,
        updateMulti: updateMulti,
        pushNode: pushNode,
        removeNode: removeNode,
        hashPin: hashPin,
        masukDenganBukti: masukDenganBukti,
        hapusBuktiSesi: hapusBuktiSesi
    };

    // Nama-nama helper datar (sesuai dokumentasi integrasi halaman lain)
    window.ensureAuthSession = ensureAuthSession;
    window.uidAktif = uidAktif;
    window.dbRef = dbRef;
    window.readOnce = readOnce;
    window.setNode = setNode;
    window.updateNode = updateNode;
    window.updateMulti = updateMulti;
    window.pushNode = pushNode;
    window.removeNode = removeNode;
})();
