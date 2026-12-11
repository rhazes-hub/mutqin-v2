/* ============================================================
   MUTQIN v3 — STUB DATABASE UNTUK UJI COBA OFFLINE
   Aktif HANYA bila dibuka dengan: index.html?uji=stub
   (config.js yang memuat file ini). Tidak ada koneksi ke Firebase;
   semua data disimpan di localStorage browser ini saja.
   Berguna untuk mencoba tampilan/fitur tanpa risiko data asli.
   ============================================================ */

(function () {
    'use strict';

    const KUNCI_DB = 'mutqin_stub_db';
    const KUNCI_UID = 'mutqin_stub_uid';

    // ---------- Penyimpanan pohon JSON ----------
    function muatPohon() {
        try { return JSON.parse(localStorage.getItem(KUNCI_DB)) || {}; } catch (e) { return {}; }
    }
    let pohon = muatPohon();
    function simpanPohon() { try { localStorage.setItem(KUNCI_DB, JSON.stringify(pohon)); } catch (e) { /* penuh */ } }

    function segmen(path) { return String(path || '').split('/').filter(Boolean); }
    function bacaPath(path) {
        let node = pohon;
        for (const s of segmen(path)) {
            if (node === null || typeof node !== 'object') return null;
            node = node[s];
            if (node === undefined) return null;
        }
        return node;
    }
    function tulisPath(path, nilai) {
        const s = segmen(path);
        if (!s.length) { pohon = nilai || {}; return; }
        let node = pohon;
        for (let i = 0; i < s.length - 1; i++) {
            if (node[s[i]] === null || typeof node[s[i]] !== 'object' || node[s[i]] === undefined) node[s[i]] = {};
            node = node[s[i]];
        }
        if (nilai === null || nilai === undefined) delete node[s[s.length - 1]];
        else node[s[s.length - 1]] = nilai;
    }

    // ---------- Listener ----------
    const pendengar = [];
    function beriSnapshot(ref) {
        let nilai = bacaPath(ref.path);
        if (ref.query && nilai && typeof nilai === 'object' && !Array.isArray(nilai)) {
            const hasil = {};
            Object.keys(nilai).forEach(k => {
                const item = nilai[k];
                if (item && typeof item === 'object' && String(item[ref.query.field]) === String(ref.query.nilai)) hasil[k] = item;
            });
            nilai = hasil;
        }
        return { val: () => nilai };
    }
    function umumkanPerubahan() {
        pendengar.slice().forEach(p => {
            try { p.cb(beriSnapshot(p.ref)); } catch (e) { console.warn('stub listener error', e); }
        });
    }

    // ---------- Ref palsu ----------
    // Simulasi rules pada binding login (uidToUser/*): hash harus cocok seperti aturan asli
    function validasiBinding(nilai) {
        if (!nilai || typeof nilai !== 'object') return null;
        const hashTersimpan = nilai.role === 'admin'
            ? (bacaPath('mutqin_v2/akunAdmin') || {}).hash
            : ((bacaPath('mutqin_v2/' + (nilai.role === 'guru' ? 'akunGuru' : 'akunSiswa') + '/' + (nilai.id || '')) || {}).hash);
        if (hashTersimpan !== nilai.hash) {
            return { code: 'PERMISSION_DENIED', message: 'simulasi rules: PIN salah (hash tidak cocok)' };
        }
        return null;
    }
    function buatRef(path, query) {
        const adalahBinding = String(path).indexOf('mutqin_v2/uidToUser/') === 0;
        const ref = {
            path: path,
            query: query || null,
            child(sub) { return buatRef(path + '/' + sub, null); },
            orderByChild(field) { return buatRef(path, Object.assign({}, query, { field: field, nilai: undefined })); },
            equalTo(v) { return buatRef(path, Object.assign({}, query, { nilai: v })); },
            on(event, cb, gagal) {
                if (event !== 'value') { console.warn('stub: event ' + event + ' tidak didukung'); return cb; }
                pendengar.push({ ref: ref, cb: cb });
                setTimeout(() => { try { cb(beriSnapshot(ref)); } catch (e) { if (gagal) gagal(e); } }, 0);
                return cb;
            },
            off(event, cb) {
                const i = pendengar.findIndex(p => p.ref === ref && p.cb === cb);
                if (i !== -1) pendengar.splice(i, 1);
            },
            once(event) {
                return new Promise((selesai) => setTimeout(() => selesai(beriSnapshot(ref)), 0));
            },
            set(nilai) {
                return new Promise((selesai, gagal) => {
                    const salah = adalahBinding ? validasiBinding(nilai) : null;
                    if (salah) return setTimeout(() => gagal(salah), 0);
                    tulisPath(path, nilai === undefined ? null : nilai);
                    simpanPohon(); umumkanPerubahan(); selesai('ok');
                });
            },
            update(obj) {
                return new Promise((selesai, gagal) => {
                    if (adalahBinding) {
                        const gabungan = (function () { const base = bacaPath(path) || {}; return Object.assign({}, base, obj); })();
                        const salah = validasiBinding(gabungan);
                        if (salah) return setTimeout(() => gagal(salah), 0);
                    }
                    Object.keys(obj || {}).forEach(k => tulisPath(path + '/' + k, obj[k]));
                    simpanPohon(); umumkanPerubahan(); selesai('ok');
                });
            },
            remove() { return ref.set(null); },
            push(nilai) {
                const id = 'push_' + Date.now() + Math.random().toString(36).slice(2, 6);
                tulisPath(path + '/' + id, nilai);
                simpanPohon(); umumkanPerubahan();
                return Promise.resolve(buatRef(path + '/' + id));
            }
        };
        return ref;
    }

    // ---------- Firebase palsu ----------
    window.firebase = {
        initializeApp() { /* stub: tidak perlu */ },
        database() {
            if (!window.firebase.__db) {
                window.firebase.__db = {
                    ref(path) {
                        const p = String(path || '');
                        if (p === '.info/connected') {
                            return {
                                on(event, cb) { setTimeout(() => cb({ val: () => true }), 0); return cb; },
                                off() {}
                            };
                        }
                        return buatRef(p);
                    }
                };
            }
            return window.firebase.__db;
        },
        auth() {
            if (!window.firebase.__auth) {
                window.firebase.__auth = {
                    signInAnonymously() {
                        return new Promise((selesai) => {
                            let uid = null;
                            try { uid = localStorage.getItem(KUNCI_UID); } catch (e) {}
                            if (!uid) { uid = 'uji-' + Math.random().toString(36).slice(2, 12); try { localStorage.setItem(KUNCI_UID, uid); } catch (e) {} }
                            setTimeout(() => selesai({ user: { uid: uid } }), 0);
                        });
                    }
                };
            }
            return window.firebase.__auth;
        }
    };

    // ---------- Simulasi rules pada login (binding uidToUser) ----------
    // Mengalahkan tujuan uji bila PIN salah juga diterima, maka tulisan ke
    // uidToUser/<uid> diperiksa seperti aturan asli: hash harus cocok.

    // ---------- Data contoh bila localStorage masih kosong ----------
    setTimeout(async () => {
        const halaqahKini = bacaPath('mutqin_v2/halaqah');
        if ((!halaqahKini || Object.keys(halaqahKini).length === 0) && window.MutqinAuthModule) {
            try {
                const hash = window.MutqinAuthModule.hashPin;
                const hAdmin = await hash('@123456');
                const hGuru = await hash('123456');
                const hSiswa = await hash('12345');
                const uid = (() => { try { return localStorage.getItem(KUNCI_UID) || 'uji'; } catch (e) { return 'uji'; } })();
                const idGuru = 'g_uji_1';
                const idS1 = 's_uji_1';
                const idS2 = 's_uji_2';
                const sekarang = Date.now();
                tulisPath('mutqin_v2/system/status', { terinisialisasi: true, versi: 3, waktu: sekarang });
                tulisPath('mutqin_v2/akunAdmin', { hash: hAdmin });
                tulisPath('mutqin_v2/halaqah/' + encodeURIComponent('Halaqah Abu Bakar'), { nomor: 1, ruang: 'Ruang 1' });
                tulisPath('mutqin_v2/halaqah/' + encodeURIComponent('Halaqah Umar Bin Khattab'), { nomor: 2, ruang: 'Ruang 2' });
                tulisPath('mutqin_v2/guru/' + idGuru, { nama: 'Ustadz Abdullah', halaqah: 'Halaqah Abu Bakar', dibuatPada: sekarang });
                tulisPath('mutqin_v2/akunGuru/' + idGuru, { hash: hGuru, halaqah: 'Halaqah Abu Bakar' });
                tulisPath('mutqin_v2/siswa/' + idS1, { nama: 'Ahmad Zaki', halaqah: 'Halaqah Abu Bakar', syahadah: 'Syahadah 1', dibuatPada: sekarang });
                tulisPath('mutqin_v2/akunSiswa/' + idS1, { hash: hSiswa, halaqah: 'Halaqah Abu Bakar' });
                tulisPath('mutqin_v2/siswa/' + idS2, { nama: 'Fatimah Az-Zahra', halaqah: 'Halaqah Abu Bakar', syahadah: 'Syahadah 2', dibuatPada: sekarang + 1 });
                tulisPath('mutqin_v2/akunSiswa/' + idS2, { hash: hSiswa, halaqah: 'Halaqah Abu Bakar' });
                tulisPath('mutqin_v2/setoran/st_uji_1', {
                    ts: sekarang, tanggal: new Date(sekarang).toLocaleDateString('id-ID', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }),
                    santriId: idS1, santriNama: 'Ahmad Zaki', halaqah: 'Halaqah Abu Bakar', guruId: idGuru, guruNama: 'Ustadz Abdullah',
                    jenis: 'Ziyadah', surah: 'Al-Mulk', ayatDari: '1', ayatSampai: '15', nilai: 88,
                    predikat: "جَيِّد — Jayyid (Baik)", catatan: 'Alhamdulillah, tetap semangat murojaah.', validasi_ortu: false
                });
                tulisPath('mutqin_v2/pengumumanUmum/pgm_uji_1', {
                    ts: sekarang, tanggal: new Date(sekarang).toLocaleDateString('id-ID', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }),
                    pembuatRole: 'admin', pembuatNama: 'Administrator', halaqah: 'SEMUA', target: 'semua',
                    judul: 'Selamat datang di MUTQIN v3', isi: 'Ini data contoh mode uji (index.html?uji=stub). Semua data hanya tersimpan di browser ini.'
                });
                simpanPohon();
                umumkanPerubahan();
                console.log('MUTQIN stub: data contoh dibuat (admin @123456, guru 123456, siswa 12345)');
            } catch (e) { console.warn('stub seed gagal', e); }
        }
    }, 100);
})();
