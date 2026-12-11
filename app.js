        // =========================================================================
        // 0. LAPISAN PENGAMAN TAMPILAN (BLOKIR AKSES KODE HTML DARI PENGGUNA)
        // =========================================================================
        (function aktifkanProteksiMutqin() {
            let waktuToast = 0;
            window.mutqinToast = function (pesan) {
                const box = document.getElementById('mutqinToast');
                if (!box) return;
                box.innerText = pesan;
                box.style.opacity = '1';
                box.style.transform = 'translate(-50%, 0)';
                clearTimeout(waktuToast);
                waktuToast = setTimeout(() => {
                    box.style.opacity = '0';
                    box.style.transform = 'translate(-50%, 8px)';
                }, 2200);
            };

            function blokir(e, pesan) {
                e.preventDefault();
                e.stopPropagation();
                if (pesan) window.mutqinToast(pesan);
                return false;
            }

            // Klik kanan / menu konteks
            document.addEventListener('contextmenu', e => blokir(e, '🔒 Menu klik kanan dinonaktifkan pada aplikasi MUTQIN.'), true);
            // Drag & drop elemen / gambar keluar halaman
            document.addEventListener('dragstart', e => blokir(e), true);
            document.addEventListener('drop', e => {
                if (e.target && e.target.type === 'file') return;
                blokir(e);
            }, true);
            // Seleksi & salin teks di luar kolom isian
            document.addEventListener('selectstart', e => {
                const t = e.target;
                if (t && (t.tagName === 'INPUT' || t.tagName === 'TEXTAREA' || t.isContentEditable)) return;
                return blokir(e);
            }, true);
            document.addEventListener('copy', e => {
                const t = e.target;
                if (t && (t.tagName === 'INPUT' || t.tagName === 'TEXTAREA')) return;
                return blokir(e, '🔒 Penyalinan konten aplikasi tidak diizinkan.');
            }, true);
            // Shortcut developer tools / view-source / save / print
            document.addEventListener('keydown', function (e) {
                const k = (e.key || '').toLowerCase();
                const kombinasiDevTools = e.ctrlKey && e.shiftKey && ['i', 'j', 'c', 'k'].includes(k);
                const kombinasiLain = e.ctrlKey && ['u', 's', 'p'].includes(k);
                if (k === 'f12' || kombinasiDevTools || kombinasiLain) {
                    return blokir(e, '🔒 Akses kode sumber & inspect dinonaktifkan.');
                }
            }, true);
            // Blokir cetak langsung dari browser (cetak resmi lewat tombol PDF aplikasi)
            window.addEventListener('beforeprint', () => window.mutqinToast('🔒 Gunakan tombol Cetak / PDF di dalam aplikasi.'));
        })();

        // =========================================================================
        // 1. MODUL DATA & AUTENTIKASI (config.js + auth.js sudah dimuat)
        //    - Root database: mutqin_v2 (node terpisah per jenis data)
        //    - Tulisan GRANULAR (hanya path yang berubah) = hemat kuota unduhan
        //    - Listener per-peran: siswa hanya menerima datanya sendiri, guru data
        //      halaqahnya, admin seluruh data. Tidak ada lagi "unduh seluruh database".
        // =========================================================================
        const authMod = window.MutqinAuthModule;
        const dbRef = (p) => authMod.dbRef(p);
        const fbAkar = firebase.database();

        function pesanGagalSimpan(err) {
            console.warn('MUTQIN gagal simpan:', err);
            window.mutqinToast('⚠️ Gagal menyimpan: ' + (err && err.code ? err.code : (err && err.message) || err));
        }

        // Pemuatan pustaka berat (Excel/PDF) hanya saat tombol export ditekan:
        // halaman awal jauh lebih ringan, fitur tetap sama.
        const cacheSkrip = {};
        function muatSkrip(url, kunci) {
            if (!cacheSkrip[kunci]) {
                cacheSkrip[kunci] = new Promise((selesai, gagal) => {
                    const s = document.createElement('script');
                    s.src = url;
                    s.onload = selesai;
                    s.onerror = () => gagal(new Error('Gagal memuat ' + url));
                    document.head.appendChild(s);
                });
            }
            return cacheSkrip[kunci];
        }
        async function pastikanXlsx() {
            if (!window.XLSX) await muatSkrip('https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js', 'xlsx');
        }
        async function pastikanHtml2pdf() {
            if (!window.html2pdf) await muatSkrip('https://cdnjs.cloudflare.com/ajax/libs/html2pdf.js/0.10.1/html2pdf.bundle.min.js', 'html2pdf');
        }

        // =========================================================================
        // 2. DAFTAR LENGKAP 114 SURAH AL-QUR'AN (TANPA NOMOR SURAT)
        // =========================================================================
        const DAFTAR_114_SURAH = [
            "Al-Fatihah", "Al-Baqarah", "Ali 'Imran", "An-Nisa'", "Al-Ma'idah",
            "Al-An'am", "Al-A'raf", "Al-Anfal", "At-Taubah", "Yunus",
            "Hud", "Yusuf", "Ar-Ra'd", "Ibrahim", "Al-Hijr",
            "An-Nahl", "Al-Isra'", "Al-Kahf", "Maryam", "Taha",
            "Al-Anbiya'", "Al-Hajj", "Al-Mu'minun", "An-Nur", "Al-Furqan",
            "Asy-Syu'ara'", "An-Naml", "Al-Qasas", "Al-'Ankabut", "Ar-Rum",
            "Luqman", "As-Sajdah", "Al-Ahzab", "Saba'", "Fatir",
            "Yasin", "As-Saffat", "Sad", "Az-Zumar", "Ghafir",
            "Fussilat", "Asy-Syura", "Az-Zukhruf", "Ad-Dukhan", "Al-Jasiyah",
            "Al-Ahqaf", "Muhammad", "Al-Fath", "Al-Hujurat", "Qaf",
            "Az-Zariyat", "At-Tur", "An-Najm", "Al-Qamar", "Ar-Rahman",
            "Al-Waqi'ah", "Al-Hadid", "Al-Mujadilah", "Al-Hasyr", "Al-Mumtahanah",
            "As-Saff", "Al-Jumu'ah", "Al-Munafiqun", "At-Taghabun", "At-Talaq",
            "At-Tahrim", "Al-Mulk", "Al-Qalam", "Al-Haqqah", "Al-Ma'arij",
            "Nuh", "Al-Jinn", "Al-Muzzammil", "Al-Muddassir", "Al-Qiyamah",
            "Al-Insan", "Al-Mursalat", "An-Naba'", "An-Nazi'at", "'Abasa",
            "At-Takwir", "Al-Infitar", "Al-Mutaffifin", "Al-Insyiqaq", "Al-Buruj",
            "At-Tariq", "Al-A'la", "Al-Ghasyiyah", "Al-Fajr", "Al-Balad",
            "Asy-Syams", "Al-Lail", "Ad-Duha", "Al-Insyirah", "At-Tin",
            "Al-'Alaq", "Al-Qadr", "Al-Bayyinah", "Az-Zalzalah", "Al-'Adiyat",
            "Al-Qari'ah", "At-Takasur", "Al-'Asr", "Al-Humazah", "Al-Fil",
            "Quraisy", "Al-Ma'un", "Al-Kausar", "Al-Kafirun", "An-Nasr",
            "Al-Lahab", "Al-Ikhlas", "Al-Falaq", "An-Nas"
        ];

        // Membersihkan nomor surah pada data lama (mis. "78. An-Naba'" -> "An-Naba'")
        function bersihNomorSurah(teks) {
            return String(teks === undefined || teks === null ? '' : teks).replace(/^\s*\d{1,3}\s*[.)]\s*/, '').trim();
        }

        function escapeHtmlMutqin(teks) {
            return String(teks === undefined || teks === null ? '' : teks)
                .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
                .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
        }

        const TEMPLATE_CATATAN_SETORAN = "Alhamdulillah tetap semangat setoran dan jangan lupa murojaah di rumah ya.";

        // =========================================================================
        // 2B. TINGKATAN SYAHADAH (9 TINGKATAN) & ASPEK PENILAIAN TASMI'
        // =========================================================================
        const DAFTAR_SYAHADAH = [
            'Syahadah 1', 'Syahadah 2', 'Syahadah 3', 'Syahadah 4', 'Syahadah 5',
            'Syahadah 6', 'Syahadah 7', 'Syahadah 8', 'Ziyadah'
        ];

        function normalisasiSyahadah(nilai) {
            const teks = String(nilai === undefined || nilai === null ? '' : nilai).trim();
            if (!teks) return DAFTAR_SYAHADAH[0];
            const cocok = DAFTAR_SYAHADAH.find(s => s.toLowerCase() === teks.toLowerCase());
            if (cocok) return cocok;
            if (/ziyadah/i.test(teks)) return 'Ziyadah';
            const angka = teks.match(/([1-8])/);
            if (angka) return 'Syahadah ' + angka[1];
            return DAFTAR_SYAHADAH[0];
        }

        function syahadahSiswa(s) {
            return normalisasiSyahadah(s && s.syahadah);
        }

        function syahadahBerikutnya(nilai) {
            const sekarang = normalisasiSyahadah(nilai);
            const idx = DAFTAR_SYAHADAH.indexOf(sekarang);
            if (idx === -1 || idx >= DAFTAR_SYAHADAH.length - 1) return DAFTAR_SYAHADAH[DAFTAR_SYAHADAH.length - 1];
            return DAFTAR_SYAHADAH[idx + 1];
        }

        function badgeSyahadahHtml(nilai) {
            const s = normalisasiSyahadah(nilai);
            const warna = s === 'Ziyadah'
                ? 'bg-purple-100 text-purple-800 border-purple-300'
                : 'bg-emerald-100 text-emerald-800 border-emerald-300';
            return `<span class="inline-block px-2 py-0.5 rounded-full border text-[10px] font-bold ${warna}">${escapeHtmlMutqin(s)}</span>`;
        }

        function opsiSyahadahHtml(terpilih) {
            const aktif = normalisasiSyahadah(terpilih);
            return DAFTAR_SYAHADAH.map(s => `<option value="${s}" ${s === aktif ? 'selected' : ''}>${s}</option>`).join('');
        }

        const ASPEK_TASMI = [
            { key: 'kelancaran', label: 'Kelancaran / Tahfidz', bobot: 'Kemampuan menyelesaikan satu juz sekali duduk tanpa terputus.' },
            { key: 'tajwid', label: 'Tajwid', bobot: 'Ketepatan hukum bacaan: mad, ghunnah, idgham, waqaf & ibtida\'.' },
            { key: 'makhraj', label: 'Makhrajul Huruf', bobot: 'Kejelasan tempat keluarnya huruf dan sifat-sifatnya.' },
            { key: 'fashohah', label: 'Fashohah & Tartil', bobot: 'Ke fasihan lafazh, irama tartil, dan keindahan bacaan.' },
            { key: 'adab', label: 'Adab & Kesiapan', bobot: 'Adab tilawah, ketenangan, dan kesiapan mental saat tasmi\'.' }
        ];

        const DAFTAR_JUZ_TASMI = Array.from({ length: 30 }, (_, i) => 'Juz ' + (30 - i));

        // =========================================================================
        // 3. STATE APLIKASI & SINKRONISASI REALTIME DATABASE
        // =========================================================================
        let dataHalaqah = [];          // [nama] terurut nomor kelompok
        let dataInfoHalaqah = {};      // { nama: { nomor, ruang } }
        let dataGuru = [];             // [{ id, nama, halaqah }]  — PIN pindah ke node akunGuru (ter-hash)
        let dataSantri = [];           // [{ id, nama, halaqah, syahadah }] — PIN pindah ke node akunSiswa (ter-hash)
        let dataSetoran = [];          // [{ id, ts, tanggal, ... }]
        let dataPengumumanUmum = [];   // pengumuman dari Administrator
        let dataPengumumanHalaqah = [];// pengumuman dari Guru Pembimbing
        let dataPengumuman = [];       // gabungan keduanya (urut terbaru)
        let dataTasmi = [];
        let dataUjian = [];
        let dataHasilUjianSiswa = [];  // hasil ujian milik siswa yang login (node hasilUjian/<id>)
        let pengaturanTasmi = { lembaga: 'MUTQIN', alamat: '', koordinator: '', penguji1: '', penguji2: '', penguji3: '', tempat: 'Kotagajah', kkm: 75, kota: '', nomorStatistik: '', tampilkanKop: true, ttdKoordinator: '' };
        let pengaturanKelas6 = { lembaga: 'MUTQIN', alamat: '', tempat: 'Kotagajah', koordinator: '', guruKelas: '' };
        let dataKelas6 = { siswa: [], nilai: {}, tambahan: {}, konfig: pengaturanKelas6 };
        const pengaturanKelompok = { mode: 'halaqah' }; // pembagian kelompok selalu per halaqah (sesuai versi terakhir)

        let currentUser = null; // { role: 'admin' | 'guru' | 'siswa', data: ... }
        let barisUjianKenaikan = []; // State baris lembar ujian kenaikan
        let opsiRataUjian = false;   // Default: rata-rata TIDAK dihitung / ditampilkan
        let ujianSiswaDiabaikan = new Set(); // santri yang sengaja dihapus guru dari lembar (tidak dimuat ulang otomatis)

        // Sinkronisasi draft lembar ujian ke database — setiap input tersimpan otomatis (debounce)
        let draftUjianRefGuru = null;
        let timerDraftUjianFirebase = null;
        let tsDraftUjianLokal = 0;

        let terinisialisasi = false;  // system/status sudah ada (database siap pakai)
        let aturanTerkunci = false;   // true = rules menolak akses (database masih mode terkunci)

        // ===== NAVIGASI DAFTAR -> DETAIL (Ujian Kenaikan, Tasmi', Kelas 6) =====
        // Prinsip: menu menampilkan daftar nama terlebih dahulu; form pengisian hanya terbuka
        // setelah salah satu nama diklik — tampilan lebih ringan & nyaman di HP/tablet/laptop.
        const navigasiDaftar = {
            ujian: 'daftar',   // 'daftar' | 'detail'
            ujianKey: null,    // kunci baris aktif (santriId / 'nama:...' / 'idx_...')
            tasmiAdmin: { mode: 'daftar', id: null },
            tasmiGuru: { mode: 'daftar', id: null },
            kelas6Admin: '',   // '' = daftar, selain itu id santri yang form-nya terbuka
            kelas6Guru: ''
        };

        function kunciBarisUjian(row, idx) {
            if (row.santriId) return row.santriId;
            if ((row.nama || '').trim()) return 'nama:' + row.nama.trim();
            return 'idx_' + idx;
        }

        function indeksBarisUjianDariKunci(kunci) {
            if (kunci === null || kunci === undefined) return -1;
            const k = String(kunci);
            const byId = barisUjianKenaikan.findIndex(r => r.santriId && r.santriId === k);
            if (byId !== -1) return byId;
            if (k.startsWith('nama:')) {
                const byNama = barisUjianKenaikan.findIndex(r => (r.nama || '').trim() === k.slice(5));
                if (byNama !== -1) return byNama;
            }
            if (k.startsWith('idx_')) {
                const i = Number(k.slice(4));
                if (barisUjianKenaikan[i]) return i;
            }
            return -1;
        }

        // Selaraskan lembar ujian guru dengan data siswa terbaru (perubahan dari admin):
        // nama/syahadah yang terhubung ikut terbarui, siswa baru di halaqah otomatis masuk,
        // siswa yang dihapus admin dari database langsung keluar dari lembar — semuanya real-time.
        function segarkanBarisUjianDariSantri() {
            if (!currentUser || currentUser.role !== 'guru') return;
            const guru = currentUser.data;
            const sudahDiisi = row => (row.status || '').trim() !== '' || (row.daftarSurat || []).some(x => (x.surat || '').trim() !== '' || (x.nilai !== '' && x.nilai !== undefined));
            const pindahKeluar = [];
            const terhapusDariDatabase = [];
            barisUjianKenaikan.forEach(row => {
                if (!row.santriId) return;
                const s = dataSantri.find(x => x.id === row.santriId);
                // Siswa dihapus admin dari database -> barisnya langsung dikeluarkan dari lembar ujian
                if (!s) { terhapusDariDatabase.push(row.santriId); return; }
                row.nama = s.nama;
                row.syahadah = syahadahSiswa(s);
                // Siswa dipindahkan keluar dari kelompok bimbingan & belum ada isian nilai -> keluarkan
                if (s.halaqah !== guru.halaqah && !sudahDiisi(row)) pindahKeluar.push(row.santriId);
            });
            if (pindahKeluar.length) barisUjianKenaikan = barisUjianKenaikan.filter(r => !pindahKeluar.includes(r.santriId));
            if (terhapusDariDatabase.length) {
                barisUjianKenaikan = barisUjianKenaikan.filter(r => !terhapusDariDatabase.includes(r.santriId));
                terhapusDariDatabase.forEach(id => ujianSiswaDiabaikan.delete(id)); // bersihkan daftar abaikan yang sudah tidak relevan
            }
            const sudahAda = new Set(barisUjianKenaikan.filter(r => r.santriId).map(r => r.santriId));
            let adaTambahan = false;
            dataSantri.filter(s => s.halaqah === guru.halaqah && !sudahAda.has(s.id) && !ujianSiswaDiabaikan.has(s.id)).forEach(s => {
                barisUjianKenaikan.push({
                    santriId: s.id,
                    nama: s.nama,
                    syahadah: syahadahSiswa(s),
                    syahadahTujuan: '',
                    daftarSurat: buatDaftarSuratDefaultUjian(11),
                    status: ''
                });
                adaTambahan = true;
            });
            if (adaTambahan || pindahKeluar.length || terhapusDariDatabase.length) simpanDraftUjianGuru();
            updateStatistikUjian();
            const wadah = document.getElementById('listUjianKenaikan');
            if (wadah && !(wadah.contains(document.activeElement) && document.activeElement.tagName === 'INPUT' && navigasiDaftar.ujian === 'detail')) {
                renderTabelUjianKenaikan();
            }
        }

        // Inisialisasi nama surah default pada form input setoran saat startup
        window.onload = function() {
            const inputSurah = document.getElementById('setoranSurah');
            if (inputSurah && !DAFTAR_114_SURAH.includes(bersihNomorSurah(inputSurah.value))) {
                inputSurah.value = DAFTAR_114_SURAH[0];
            }
            isiDropdownSyahadahStatis();
            isiDropdownJuzTasmi();
            renderKriteriaTasmi();
        };

        function isiDropdownSyahadahStatis() {
            ['guruInputSyahadahSantri', 'adminSyahadahSantri', 'editSiswaSyahadah'].forEach(id => {
                const el = document.getElementById(id);
                if (el) el.innerHTML = opsiSyahadahHtml(DAFTAR_SYAHADAH[0]);
            });
            const filter = document.getElementById('adminFilterSantriSyahadah');
            if (filter) {
                filter.innerHTML = `<option value="SEMUA">-- Semua Syahadah --</option>` + DAFTAR_SYAHADAH.map(s => `<option value="${s}">${s}</option>`).join('');
            }
        }

        function isiDropdownJuzTasmi() {
            ['tasmiJuzDefaultGuru', 'tasmiJuzDefaultAdmin'].forEach(id => {
                const el = document.getElementById(id);
                if (el) el.innerHTML = DAFTAR_JUZ_TASMI.map(j => `<option value="${j}">${j}</option>`).join('');
            });
        }

        function renderKriteriaTasmi() {
            const rentang = [
                { min: 95, max: 100 }, { min: 90, max: 94 }, { min: 80, max: 89 },
                { min: 75, max: 79 }, { min: 60, max: 74 }, { min: 0, max: 59 }
            ];
            const html = rentang.map(r => {
                const p = dapatkanPredikat(r.min === 0 ? 50 : r.min);
                return `
                    <tr>
                        <td class="p-2.5 font-bold text-slate-700 whitespace-nowrap">${r.min} – ${r.max}</td>
                        <td class="p-2.5">
                            <span class="inline-flex items-center gap-1.5 px-2 py-1 rounded-lg border text-[11px] font-bold ${p.badge}">
                                <span class="font-arab text-sm leading-none">${p.arab}</span><span>${p.latin}</span>
                            </span>
                        </td>
                        <td class="p-2.5 text-slate-600">${p.keterangan}</td>
                    </tr>
                `;
            }).join('');
            ['tbodyKriteriaTasmiGuru', 'tbodyKriteriaTasmiAdmin'].forEach(id => {
                const el = document.getElementById(id);
                if (el) el.innerHTML = html;
            });
        }

        // Fungsi sinkronisasi khusus tampilan Pembagian Kelompok secara Real-Time
        function sinkronkanPembagianKelompokRealtime() {
            const adminContainer = document.getElementById('adminKelompokContainer');
            if (adminContainer) {
                renderTabelPembagianKelompok('adminKelompokContainer', document.getElementById('adminCariKelompok')?.value || '');
            }
            const guruContainer = document.getElementById('guruKelompokContainer');
            if (guruContainer) {
                renderTabelPembagianKelompok('guruKelompokContainer', document.getElementById('guruCariKelompok')?.value || '');
            }
        }

        // Terapkan snapshot gabungan (dipakai pemulihan cadangan lokal)
        function terapkanDataSnapshot(val) {
            if (!val || typeof val !== 'object') return;
            if (val.halaqah) terapkanHalaqah(val.halaqah);
            if (val.guru) terapkanGuru(val.guru);
            if (val.siswa) terapkanSiswa(val.siswa);
            if (val.setoran) terapkanSetoran(val.setoran);
            if (val.tasmi) terapkanTasmi(val.tasmi);
            if (val.ujian) terapkanUjian(val.ujian);
            if (val.pengumumanUmum || val.pengumumanHalaqah) {
                if (val.pengumumanUmum) terapkanPengumumanUmum(val.pengumumanUmum);
                if (val.pengumumanHalaqah) terapkanPengumumanHalaqah(val.pengumumanHalaqah);
            } else if (val.pengumuman) { // cadangan versi lama
                const umum = {}, halaqah = {};
                (Array.isArray(val.pengumuman) ? val.pengumuman : Object.values(val.pengumuman)).forEach(p => {
                    if (p && p.id) (p.pembuatRole === 'admin' ? umum : halaqah)[p.id] = p;
                });
                terapkanPengumumanUmum(umum);
                terapkanPengumumanHalaqah(halaqah);
            }
            if (val.pengaturan) terapkanPengaturan(val.pengaturan);
            if (val.kelas6) terapkanKelas6(val.kelas6);
            perbaruiStatusSimpanSurat();
        }

        // Cadangan tahan-banting di localStorage perangkat: ditulis setiap SEBELUM data dikirim ke
        // Firebase, sehingga data lama tetap aman saat update aplikasi / kegagalan database.
        function simpanCadanganLokal(payload) {
            try { localStorage.setItem('mutqin_cadangan_database', JSON.stringify(payload)); } catch (e) { /* penyimpanan penuh — abaikan */ }
        }

        function bacaCadanganLokal() {
            try {
                const raw = localStorage.getItem('mutqin_cadangan_database');
                return raw ? JSON.parse(raw) : null;
            } catch (e) { return null; }
        }

        // =========================================================================
        // 3. LAPISAN DATA v3 — node terpisah + listener per peran + tulis granular
        // =========================================================================
        // Peta node (di bawah root 'mutqin_v2'):
        //   halaqah/<kunci>           { nomor, ruang }
        //   guru/<id>                 { nama, halaqah, dibuatPada }
        //   siswa/<id>                { nama, halaqah, syahadah, dibuatPada }
        //   akunGuru/<id>             { hash, halaqah }         (tidak bisa dibaca klien)
        //   akunSiswa/<id>            { hash, halaqah }         (tidak bisa dibaca klien)
        //   akunAdmin                 { hash }                  (tidak bisa dibaca klien)
        //   setoran/<id>              { ts, tanggal, santriId, ..., validasi_ortu }
        //   tasmi/<id>                { ts, santriId, ... }
        //   ujian/<id>                { ts, guruId, halaqah, baris: [...] }
        //   hasilUjian/<santriId>/<ujianId>  salinan hasil per siswa (portal siswa)
        //   pengumumanUmum/<id>       pengumuman Administrator (target: semua|guru|siswa)
        //   pengumumanHalaqah/<id>    pengumuman Guru (halaqah tertentu)
        //   pengaturan                { tasmi: {...}, kelas6: {...} }
        //   kelas6                    { siswa: {id:true}, nilai: {...}, tambahan: {...} }
        //   draftUjian/<guruId>       draft lembar ujian guru
        //   uidToUser/<uid>           binding peran (dibuat saat login, divalidasi rules)
        //   system/status             penanda database sudah siap

        function kunciHalaqah(nama) {
            // Kunci Firebase tidak boleh berisi . $ # [ ] / — amankan dengan encode
            return encodeURIComponent(String(nama || '')).replace(/\./g, '%2E');
        }

        // ---------- Penampung listener aktif ----------
        const pendengarPublik = [];
        let pendengarPeranAktif = [];

        function pasangPendengarPublik() {
            // Status koneksi (gratis, tidak memicu unduhan data)
            fbAkar.ref('.info/connected').on('value', (snap) => {
                const el = document.getElementById('statusKoneksiDb');
                if (el) el.innerText = snap.val() === true ? '🟢 Terhubung' : '🔴 Terputus';
            });
            pantauNode('halaqah', (v) => { terapkanHalaqah(v); }, pendengarPublik, 'halaqah');
            pantauNode('guru', (v) => { terapkanGuru(v); }, pendengarPublik, 'guru');
            pantauNode('siswa', (v) => { terapkanSiswa(v); }, pendengarPublik, 'siswa');
            pantauNode('system/status', (v) => { terinisialisasi = !!(v && v.terinisialisasi); tampilkanBannerKosong(); }, pendengarPublik, 'status');
        }

        function pantauNode(path, cb, wadah, nama) {
            const ref = authMod.dbRef(path);
            const cbNyata = ref.on('value', (snap) => { cb(snap.val()); segarkanTampilan(); }, (err) => {
                console.warn('Listener gagal (' + nama + '):', err && err.code);
                if (err && (err.code === 'PERMISSION_DENIED' || (err.message || '').indexOf('permission_denied') !== -1)) {
                    aturanTerkunci = true;
                    tampilkanBannerKosong();
                }
            });
            wadah.push({ ref: ref, cb: cbNyata });
            return ref;
        }

        function lepasPendengar(wadah) {
            wadah.forEach(p => { try { p.ref.off('value', p.cb); } catch (e) { /* abaikan */ } });
            wadah.length = 0;
        }

        function pasangPendengarPeran(peran) {
            lepasPendengarPeran();
            const w = pendengarPeranAktif;
            if (peran === 'admin') {
                pantauNode('setoran', (v) => terapkanSetoran(v), w, 'setoran');
                pantauNode('tasmi', (v) => terapkanTasmi(v), w, 'tasmi');
                pantauNode('ujian', (v) => terapkanUjian(v), w, 'ujian');
                pantauNode('pengumumanUmum', (v) => terapkanPengumumanUmum(v), w, 'pgm-umum');
                pantauNode('pengumumanHalaqah', (v) => terapkanPengumumanHalaqah(v), w, 'pgm-halaqah');
                pantauNode('pengaturan', (v) => terapkanPengaturan(v), w, 'pengaturan');
                pantauNode('kelas6', (v) => terapkanKelas6(v), w, 'kelas6');
            } else if (peran === 'guru') {
                // Hanya setoran & lembar ujian halaqah sendiri (hemat unduhan)
                const gid = currentUser && currentUser.data ? currentUser.data.id : '';
                const halaqahGuru = currentUser && currentUser.data ? currentUser.data.halaqah : '';
                const refSet = authMod.dbRef('setoran').orderByChild('halaqah').equalTo(halaqahGuru);
                const cbSet = refSet.on('value', (snap) => { terapkanSetoran(snap.val()); segarkanTampilan(); }, (e) => console.warn('Listener setoran guru:', e && e.code));
                w.push({ ref: refSet, cb: cbSet });
                const refUjian = authMod.dbRef('ujian').orderByChild('halaqah').equalTo(halaqahGuru);
                const cbUjian = refUjian.on('value', (snap) => { terapkanUjian(snap.val()); segarkanTampilan(); }, (e) => console.warn('Listener ujian guru:', e && e.code));
                w.push({ ref: refUjian, cb: cbUjian });
                pantauNode('tasmi', (v) => terapkanTasmi(v), w, 'tasmi');
                pantauNode('pengumumanUmum', (v) => terapkanPengumumanUmum(v), w, 'pgm-umum');
                pantauNode('pengumumanHalaqah', (v) => terapkanPengumumanHalaqah(v), w, 'pgm-halaqah');
                pantauNode('pengaturan', (v) => terapkanPengaturan(v), w, 'pengaturan');
                pantauNode('kelas6', (v) => terapkanKelas6(v), w, 'kelas6');
                // Draft ujian dipantau terpisah oleh pantauDraftUjianGuru() (dipanggil saat login guru)
            } else if (peran === 'siswa') {
                const idSaya = currentUser && currentUser.data ? currentUser.data.id : '';
                const halaqahSaya = currentUser && currentUser.data ? currentUser.data.halaqah : '';
                const refSet = authMod.dbRef('setoran').orderByChild('santriId').equalTo(idSaya);
                const cbSet = refSet.on('value', (snap) => { terapkanSetoran(snap.val()); segarkanTampilan(); }, (e) => console.warn('Listener setoran siswa:', e && e.code));
                w.push({ ref: refSet, cb: cbSet });
                const refTasmi = authMod.dbRef('tasmi').orderByChild('santriId').equalTo(idSaya);
                const cbTasmi = refTasmi.on('value', (snap) => { terapkanTasmi(snap.val()); segarkanTampilan(); }, (e) => console.warn('Listener tasmi siswa:', e && e.code));
                w.push({ ref: refTasmi, cb: cbTasmi });
                const refHasil = authMod.dbRef('hasilUjian/' + idSaya);
                const cbHasil = refHasil.on('value', (snap) => { terapkanHasilUjianSiswa(snap.val()); segarkanTampilan(); }, (e) => console.warn('Listener hasil ujian:', e && e.code));
                w.push({ ref: refHasil, cb: cbHasil });
                pantauNode('pengumumanUmum', (v) => terapkanPengumumanUmum(v), w, 'pgm-umum');
                const refPgm = authMod.dbRef('pengumumanHalaqah').orderByChild('halaqah').equalTo(halaqahSaya);
                const cbPgm = refPgm.on('value', (snap) => { terapkanPengumumanHalaqah(snap.val()); segarkanTampilan(); }, (e) => console.warn('Listener pengumuman siswa:', e && e.code));
                w.push({ ref: refPgm, cb: cbPgm });
            }
        }

        function lepasPendengarPeran() {
            lepasPendengar(pendengarPeranAktif);
        }

        // Segarkan tampilan sesuai peran aktif (dipanggil setiap data berubah)
        function segarkanTampilan() {
            renderDropdownLogin();
            sinkronkanPembagianKelompokRealtime();
            tampilkanBannerKosong();
            if (currentUser && currentUser.role === 'guru' && currentUser.data) {
                const g = dataGuru.find(x => x.id === currentUser.data.id);
                if (g) currentUser.data = g;
            }
            if (!currentUser) return;
            if (currentUser.role === 'admin') renderSemuaAdmin();
            if (currentUser.role === 'guru') { segarkanBarisUjianDariSantri(); renderSemuaGuru(); }
            if (currentUser.role === 'siswa') renderDashboardSiswa();
        }

        // ---------- Penerap data per node ----------
        function terapkanHalaqah(val) {
            const daftar = [];
            const info = {};
            (val ? Object.keys(val) : []).forEach(k => {
                const nama = decodeURIComponent(k);
                const v = val[k] || {};
                daftar.push(nama);
                info[nama] = { nomor: Number(v.nomor) || daftar.length, ruang: v.ruang || '' };
            });
            daftar.sort((a, b) => (info[a].nomor - info[b].nomor) || a.localeCompare(b, 'id'));
            dataHalaqah = daftar;
            dataInfoHalaqah = info;
        }

        function terapkanGuru(val) {
            dataGuru = (val ? Object.keys(val) : []).map(id => Object.assign({ id: id }, val[id]))
                .filter(g => g && g.nama)
                .sort((a, b) => (Number(a.dibuatPada) || 0) - (Number(b.dibuatPada) || 0) || (a.nama || '').localeCompare(b.nama || '', 'id'));
        }

        function terapkanSiswa(val) {
            dataSantri = (val ? Object.keys(val) : []).map(id => Object.assign({ id: id }, val[id]))
                .filter(s => s && s.nama)
                .map(s => Object.assign(s, { syahadah: normalisasiSyahadah(s.syahadah) }))
                .sort((a, b) => (a.nama || '').localeCompare(b.nama || '', 'id'));
        }

        function terapkanSetoran(val) {
            dataSetoran = (val ? Object.keys(val) : []).map(id => Object.assign({ id: id }, val[id]))
                .filter(st => st && st.santriId)
                .map(st => Object.assign(st, { surah: bersihNomorSurah(st.surah) }))
                .sort((a, b) => (Number(b.ts) || 0) - (Number(a.ts) || 0));
        }

        function terapkanTasmi(val) {
            dataTasmi = (val ? Object.keys(val) : []).map(id => Object.assign({ id: id }, val[id]))
                .filter(t => t && t.santriId)
                .sort((a, b) => (Number(b.ts) || 0) - (Number(a.ts) || 0));
        }

        function terapkanUjian(val) {
            dataUjian = (val ? Object.keys(val) : []).map(id => Object.assign({ id: id }, val[id]))
                .filter(l => l && typeof l === 'object')
                .map(l => Object.assign(l, { baris: normalisasiBarisUjian(l.baris) }))
                .sort((a, b) => (Number(b.ts) || 0) - (Number(a.ts) || 0));
        }

        function terapkanHasilUjianSiswa(val) {
            dataHasilUjianSiswa = (val ? Object.keys(val) : []).map(idUjian => {
                const h = val[idUjian] || {};
                return {
                    lembar: {
                        tempatTanggal: h.tempatTanggal || h.tanggalSimpan || '-',
                        tanggalSimpan: h.tanggalSimpan || '',
                        pengampu: h.pengampu || '',
                        penguji: h.penguji || '',
                        level: h.level || '',
                        tampilRata: h.tampilRata === true
                    },
                    baris: {
                        syahadahAwal: h.syahadahAwal || '',
                        syahadahBaru: h.syahadahBaru || '',
                        status: h.status || '',
                        daftarSurat: h.daftarSurat || []
                    },
                    ts: Number(h.ts) || 0
                };
            }).sort((a, b) => b.ts - a.ts);
        }

        function terapkanPengumumanUmum(val) {
            dataPengumumanUmum = (val ? Object.keys(val) : []).map(id => Object.assign({ id: id, pembuatRole: 'admin', pembuatNama: 'Administrator', halaqah: 'SEMUA' }, val[id]))
                .filter(p => p && p.judul);
            gabungkanPengumuman();
        }

        function terapkanPengumumanHalaqah(val) {
            dataPengumumanHalaqah = (val ? Object.keys(val) : []).map(id => Object.assign({ id: id, pembuatRole: 'guru' }, val[id]))
                .filter(p => p && p.judul);
            gabungkanPengumuman();
        }

        function gabungkanPengumuman() {
            dataPengumuman = dataPengumumanUmum.concat(dataPengumumanHalaqah)
                .sort((a, b) => (Number(b.ts) || 0) - (Number(a.ts) || 0));
        }

        function terapkanPengaturan(val) {
            val = val || {};
            pengaturanTasmi = Object.assign({ lembaga: 'MUTQIN', alamat: '', koordinator: '', penguji1: '', penguji2: '', penguji3: '', tempat: 'Kotagajah', kkm: 75, kota: '', nomorStatistik: '', tampilkanKop: true, ttdKoordinator: '' }, val.tasmi || {}, pengaturanSuratBelumDisimpan);
            pengaturanKelas6 = Object.assign({ lembaga: 'MUTQIN', alamat: '', tempat: 'Kotagajah', koordinator: '', guruKelas: '' }, val.kelas6 || {}, konfigKelas6BelumDisimpan);
            dataKelas6.konfig = pengaturanKelas6;
        }

        function terapkanKelas6(val) {
            val = val || {};
            const siswaList = val.siswa && typeof val.siswa === 'object' ? Object.keys(val.siswa) : (Array.isArray(val.siswa) ? val.siswa.slice() : []);
            dataKelas6.siswa = siswaList;
            dataKelas6.nilai = val.nilai || {};
            dataKelas6.tambahan = val.tambahan || {};
        }

        // ---------- Tulisan granular (hanya path yang berubah) ----------
        async function simpanSantriBaru(santri, pin) {
            if (!santri || !santri.id) return;
            const hash = await authMod.hashPin(pin || '12345');
            simpanCadanganLokal(susunPayloadCadangan());
            await authMod.updateMulti({
                ['siswa/' + santri.id]: { nama: santri.nama, halaqah: santri.halaqah, syahadah: santri.syahadah || 'Syahadah 1', dibuatPada: Date.now() },
                ['akunSiswa/' + santri.id]: { hash: hash, halaqah: santri.halaqah }
            }).catch(pesanGagalSimpan);
        }

        async function simpanSantriEdit(id, nama, halaqah, syahadah, pinBaru) {
            const upd = { ['siswa/' + id]: { nama: nama, halaqah: halaqah, syahadah: syahadah } };
            if (pinBaru) {
                const hash = await authMod.hashPin(pinBaru);
                upd['akunSiswa/' + id] = { hash: hash, halaqah: halaqah };
            } else {
                upd['akunSiswa/' + id + '/halaqah'] = halaqah;
            }
            dataSetoran.forEach(st => { if (st.santriId === id) { upd['setoran/' + st.id + '/santriNama'] = nama; upd['setoran/' + st.id + '/halaqah'] = halaqah; } });
            dataTasmi.forEach(t => { if (t.santriId === id) { upd['tasmi/' + t.id + '/santriNama'] = nama; upd['tasmi/' + t.id + '/halaqah'] = halaqah; upd['tasmi/' + t.id + '/syahadah'] = syahadah; } });
            simpanCadanganLokal(susunPayloadCadangan());
            await authMod.updateMulti(upd).catch(pesanGagalSimpan);
        }

        async function hapusSiswaDb(ids) {
            const upd = {};
            ids.forEach(id => { upd['siswa/' + id] = null; upd['akunSiswa/' + id] = null; });
            dataSantri = dataSantri.filter(s => !ids.includes(s.id));
            simpanCadanganLokal(susunPayloadCadangan());
            await authMod.updateMulti(upd).catch(pesanGagalSimpan);
        }

        async function simpanGuruBaru(guru, pin) {
            const hash = await authMod.hashPin(pin || 'guru123');
            simpanCadanganLokal(susunPayloadCadangan());
            await authMod.updateMulti({
                ['guru/' + guru.id]: { nama: guru.nama, halaqah: guru.halaqah, dibuatPada: Date.now() },
                ['akunGuru/' + guru.id]: { hash: hash, halaqah: guru.halaqah }
            }).catch(pesanGagalSimpan);
        }

        async function simpanGuruEdit(id, nama, halaqah, pinBaru, namaLama) {
            const upd = { ['guru/' + id]: { nama: nama, halaqah: halaqah } };
            if (pinBaru) {
                const hash = await authMod.hashPin(pinBaru);
                upd['akunGuru/' + id] = { hash: hash, halaqah: halaqah };
            } else {
                upd['akunGuru/' + id + '/halaqah'] = halaqah;
            }
            if (namaLama && namaLama !== nama) {
                dataSetoran.forEach(st => { if (st.guruId === id || st.guruNama === namaLama) upd['setoran/' + st.id + '/guruNama'] = nama; });
            }
            simpanCadanganLokal(susunPayloadCadangan());
            await authMod.updateMulti(upd).catch(pesanGagalSimpan);
        }

        async function hapusGuruDb(ids) {
            const upd = {};
            ids.forEach(id => { upd['guru/' + id] = null; upd['akunGuru/' + id] = null; });
            dataGuru = dataGuru.filter(g => !ids.includes(g.id));
            simpanCadanganLokal(susunPayloadCadangan());
            await authMod.updateMulti(upd).catch(pesanGagalSimpan);
        }

        async function simpanSetoranBaru(setoran) {
            setoran.ts = Date.now();
            simpanCadanganLokal(susunPayloadCadangan());
            await authMod.setNode('setoran/' + setoran.id, setoran).catch(pesanGagalSimpan);
        }

        async function hapusSetoranDb(ids) {
            const upd = {};
            ids.forEach(id => { upd['setoran/' + id] = null; });
            dataSetoran = dataSetoran.filter(st => !ids.includes(st.id));
            simpanCadanganLokal(susunPayloadCadangan());
            await authMod.updateMulti(upd).catch(pesanGagalSimpan);
        }

        async function validasiSetoranDb(setoranId) {
            simpanCadanganLokal(susunPayloadCadangan());
            await authMod.updateNode('setoran/' + setoranId, { validasi_ortu: true }).catch(pesanGagalSimpan);
        }

        async function simpanHalaqahBaru(nama, nomor, ruang) {
            simpanCadanganLokal(susunPayloadCadangan());
            await authMod.setNode('halaqah/' + kunciHalaqah(nama), { nomor: nomor, ruang: ruang }).catch(pesanGagalSimpan);
        }

        async function simpanRenameHalaqah(namaLama, namaBaru) {
            const upd = {};
            upd['halaqah/' + kunciHalaqah(namaLama)] = null;
            upd['halaqah/' + kunciHalaqah(namaBaru)] = { nomor: (dataInfoHalaqah[namaBaru] || {}).nomor || 1, ruang: (dataInfoHalaqah[namaBaru] || {}).ruang || '' };
            dataSantri.forEach(s => { if (s.halaqah === namaBaru) { upd['siswa/' + s.id + '/halaqah'] = namaBaru; upd['akunSiswa/' + s.id + '/halaqah'] = namaBaru; } });
            dataGuru.forEach(g => { if (g.halaqah === namaBaru) { upd['guru/' + g.id + '/halaqah'] = namaBaru; upd['akunGuru/' + g.id + '/halaqah'] = namaBaru; } });
            dataSetoran.forEach(st => { if (st.halaqah === namaBaru) upd['setoran/' + st.id + '/halaqah'] = namaBaru; });
            dataTasmi.forEach(t => { if (t.halaqah === namaBaru) upd['tasmi/' + t.id + '/halaqah'] = namaBaru; });
            dataUjian.forEach(l => { (l.baris || []).forEach((b, i) => { if (b.halaqah === namaBaru) upd['ujian/' + l.id + '/baris/' + i + '/halaqah'] = namaBaru; }); });
            simpanCadanganLokal(susunPayloadCadangan());
            await authMod.updateMulti(upd).catch(pesanGagalSimpan);
        }

        function simpanPengumumanUmum(p) {
            p.ts = Date.now();
            simpanCadanganLokal(susunPayloadCadangan());
            authMod.setNode('pengumumanUmum/' + p.id, p).catch(pesanGagalSimpan);
        }

        function simpanPengumumanHalaqah(p) {
            p.ts = Date.now();
            simpanCadanganLokal(susunPayloadCadangan());
            authMod.setNode('pengumumanHalaqah/' + p.id, p).catch(pesanGagalSimpan);
        }

        function bersihTasmiUntukDb(t) {
            const salin = Object.assign({}, t);
            delete salin.id;
            return salin;
        }

        function simpanTasmiBaru(item) {
            item.ts = Date.now();
            simpanCadanganLokal(susunPayloadCadangan());
            authMod.setNode('tasmi/' + item.id, bersihTasmiUntukDb(item)).catch(pesanGagalSimpan);
        }

        let timerSimpanTasmi = 0;
        function simpanKeFirebaseTasmiRingan(id) {
            clearTimeout(timerSimpanTasmi);
            timerSimpanTasmi = setTimeout(() => {
                const item = dataTasmi.find(t => t.id === id);
                if (item) authMod.updateNode('tasmi/' + id, { nilaiAspek: item.nilaiAspek || {}, status: item.status }).catch(pesanGagalSimpan);
            }, 600);
        }

        async function hapusTasmiDb(ids) {
            const upd = {};
            ids.forEach(id => { upd['tasmi/' + id] = null; });
            dataTasmi = dataTasmi.filter(t => !ids.includes(t.id));
            simpanCadanganLokal(susunPayloadCadangan());
            await authMod.updateMulti(upd).catch(pesanGagalSimpan);
        }

        // Simpan lembar ujian (arsip + salinan hasil per siswa + update syahadah) dalam SATU update atomik
        function simpanUjianBanyak(daftarLembar) {
            const upd = {};
            daftarLembar.forEach(lembar => {
                lembar.ts = Date.now();
                const id = lembar.id;
                upd['ujian/' + id] = lembar;
                (lembar.baris || []).forEach(b => {
                    if (!b.santriId) return;
                    upd['siswa/' + b.santriId + '/syahadah'] = b.syahadahBaru || b.syahadahAwal;
                    const siswaObj = dataSantri.find(s => s.id === b.santriId);
                    upd['akunSiswa/' + b.santriId + '/halaqah'] = (siswaObj && siswaObj.halaqah) || b.halaqah || '';
                    upd['hasilUjian/' + b.santriId + '/' + id] = {
                        ts: lembar.ts,
                        tanggalSimpan: lembar.tanggalSimpan || '',
                        pengampu: lembar.pengampu || '',
                        level: lembar.level || '',
                        tempatTanggal: lembar.tempatTanggal || '',
                        penguji: lembar.penguji || '',
                        halaqah: b.halaqah || '',
                        tampilRata: lembar.tampilRata === true,
                        syahadahAwal: b.syahadahAwal || '',
                        syahadahBaru: b.syahadahBaru || '',
                        status: b.status || '',
                        daftarSurat: b.daftarSurat || [],
                        rata: b.rata === undefined ? null : b.rata
                    };
                });
            });
            dataTasmi.forEach(t => {
                const kena = daftarLembar.some(l => (l.baris || []).some(b => b.santriId === t.santriId));
                if (kena) {
                    const s = dataSantri.find(x => x.id === t.santriId);
                    if (s) upd['tasmi/' + t.id + '/syahadah'] = syahadahSiswa(s);
                }
            });
            simpanCadanganLokal(susunPayloadCadangan());
            authMod.updateMulti(upd).catch(pesanGagalSimpan);
            perbaruiTampilanKapasitasJikaTerlihat();
        }

        async function hapusUjianDb(ids) {
            const upd = {};
            ids.forEach(id => {
                const lembar = dataUjian.find(l => l.id === id);
                upd['ujian/' + id] = null;
                if (lembar) (lembar.baris || []).forEach(b => { if (b.santriId) upd['hasilUjian/' + b.santriId + '/' + id] = null; });
            });
            dataUjian = dataUjian.filter(l => !ids.includes(l.id));
            simpanCadanganLokal(susunPayloadCadangan());
            await authMod.updateMulti(upd).catch(pesanGagalSimpan);
            renderArsipUjian('admin');
            window.mutqinToast('🗑️ Arsip ujian dihapus.');
        }

        function simpanPengaturanSuratDb() {
            if (!currentUser || currentUser.role !== 'admin') return;
            simpanCadanganLokal(susunPayloadCadangan());
            authMod.updateNode('pengaturan', { tasmi: pengaturanTasmi, kelas6: pengaturanKelas6 }).catch(pesanGagalSimpan);
        }

        async function imporseSantriBanyak(daftar) {
            // daftar: [{ nama, halaqah, syahadah, pin }]
            const upd = {};
            const baru = [];
            daftar.forEach(s => {
                const id = 's_' + Date.now() + '_' + Math.random().toString(36).slice(2, 7);
                baru.push({ id: id, nama: s.nama, halaqah: s.halaqah, syahadah: normalisasiSyahadah(s.syahadah), pin: s.pin });
            });
            for (const s of baru) {
                const hash = await authMod.hashPin(s.pin || '12345');
                upd['siswa/' + s.id] = { nama: s.nama, halaqah: s.halaqah, syahadah: s.syahadah, dibuatPada: Date.now() };
                upd['akunSiswa/' + s.id] = { hash: hash, halaqah: s.halaqah };
            }
            simpanCadanganLokal(susunPayloadCadangan());
            const kunciSemua = Object.keys(upd);
            for (let mulai = 0; mulai < kunciSemua.length; mulai += 400) {
                const potongan = {};
                kunciSemua.slice(mulai, mulai + 400).forEach(k => { potongan[k] = upd[k]; });
                try { await authMod.updateMulti(potongan); } catch (e) { pesanGagalSimpan(e); }
            }
        }

        async function imporseGuruBanyak(daftar) {
            const upd = {};
            for (const g of daftar) {
                const id = 'g_' + Date.now() + '_' + Math.random().toString(36).slice(2, 7);
                const hash = await authMod.hashPin(g.pin || '123456');
                upd['guru/' + id] = { nama: g.nama, halaqah: g.halaqah, dibuatPada: Date.now() };
                upd['akunGuru/' + id] = { hash: hash, halaqah: g.halaqah };
                if (g.halaqah && !dataHalaqah.includes(g.halaqah)) {
                    upd['halaqah/' + kunciHalaqah(g.halaqah)] = { nomor: dataHalaqah.length + 1, ruang: '' };
                    dataHalaqah.push(g.halaqah);
                    dataInfoHalaqah[g.halaqah] = { nomor: dataHalaqah.length, ruang: '' };
                }
            }
            simpanCadanganLokal(susunPayloadCadangan());
            const kunciSemua = Object.keys(upd);
            for (let mulai = 0; mulai < kunciSemua.length; mulai += 400) {
                const potongan = {};
                kunciSemua.slice(mulai, mulai + 400).forEach(k => { potongan[k] = upd[k]; });
                try { await authMod.updateMulti(potongan); } catch (e) { pesanGagalSimpan(e); }
            }
        }

        // ---------- Pengaturan awal & cadangan ----------
        async function cobaInisialisasi(passwordDipilih) {
            try {
                const hash = await authMod.hashPin(passwordDipilih);
                await authMod.updateMulti({
                    'akunAdmin': { hash: hash },
                    'system/status': { terinisialisasi: true, versi: 3, waktu: Date.now() }
                });
                terinisialisasi = true;
                return true;
            } catch (e) { console.warn('Inisialisasi ditolak (mungkin sudah ada):', e && e.code); return false; }
        }

        function susunPayloadCadangan() {
            return {
                versi: 3,
                waktu: Date.now(),
                halaqah: dataHalaqah.reduce((o, nama) => { o[kunciHalaqah(nama)] = dataInfoHalaqah[nama] || {}; return o; }, {}),
                guru: dataGuru.reduce((o, g) => { o[g.id] = { nama: g.nama, halaqah: g.halaqah, dibuatPada: g.dibuatPada || null }; return o; }, {}),
                siswa: dataSantri.reduce((o, s) => { o[s.id] = { nama: s.nama, halaqah: s.halaqah, syahadah: s.syahadah, dibuatPada: s.dibuatPada || null }; return o; }, {}),
                setoran: dataSetoran.reduce((o, st) => { const c = Object.assign({}, st); delete c.id; o[st.id] = c; return o; }, {}),
                tasmi: dataTasmi.reduce((o, t) => { o[t.id] = bersihTasmiUntukDb(t); return o; }, {}),
                ujian: dataUjian.reduce((o, l) => { const c = Object.assign({}, l); delete c.id; o[l.id] = c; return o; }, {}),
                pengumumanUmum: dataPengumumanUmum.reduce((o, p) => { const c = Object.assign({}, p); delete c.id; o[p.id] = c; return o; }, {}),
                pengumumanHalaqah: dataPengumumanHalaqah.reduce((o, p) => { const c = Object.assign({}, p); delete c.id; o[p.id] = c; return o; }, {}),
                pengaturan: { tasmi: pengaturanTasmi, kelas6: pengaturanKelas6 },
                kelas6: { siswa: dataKelas6.siswa.reduce((o, id) => { o[id] = true; return o; }, {}), nilai: dataKelas6.nilai, tambahan: dataKelas6.tambahan }
            };
        }

        async function pulihkanCadanganLokal() {
            const cadangan = bacaCadanganLokal();
            if (!cadangan) return alert('Tidak ada cadangan lokal di perangkat ini.');
            if (!confirm('Pulihkan seluruh data dari cadangan lokal perangkat ke database?\n\nOperasi ini menulis ulang banyak node. Lanjutkan?')) return;
            try {
                let payload;
                if (cadangan.versi === 3) payload = cadangan;
                else payload = konversiPayloadLama(cadangan);
                const kunci = Object.keys(payload);
                for (const k of kunci) {
                    if (k === 'versi' || k === 'waktu') continue;
                    const isi = payload[k];
                    if (!isi || typeof isi !== 'object') continue;
                    const potongan = {};
                    Object.keys(isi).forEach(kk => { potongan[k + '/' + kk] = isi[kk]; });
                    if (Object.keys(potongan).length) await authMod.updateMulti(potongan);
                }
                await authMod.updateMulti({ 'system/status': { terinisialisasi: true, versi: 3, waktu: Date.now() } }).catch(() => {});
                alert('✅ Data berhasil dipulihkan ke database.');
            } catch (e) {
                alert('Gagal memulihkan: ' + (e && e.message ? e.message : e));
            }
        }

        // Konversi cadangan versi lama (isi 'mutqin_data') ke node baru
        function konversiPayloadLama(val) {
            const keObj = (arr) => (Array.isArray(arr) ? arr : Object.values(arr || {})).filter(Boolean);
            const hasil = { halaqah: {}, guru: {}, siswa: {}, setoran: {}, tasmi: {}, ujian: {}, pengumumanUmum: {}, pengumumanHalaqah: {}, pengaturan: {}, kelas6: {}, system: {} };
            keObj(val.halaqah).forEach((h, i) => {
                const info = (val.info_halaqah || {})[h] || {};
                hasil.halaqah[kunciHalaqah(h)] = { nomor: Number(info.nomor) || i + 1, ruang: info.ruang || '' };
            });
            keObj(val.guru).forEach(g => { if (g && g.id) hasil.guru[g.id] = { nama: g.nama, halaqah: g.halaqah, dibuatPada: null }; });
            keObj(val.santri).forEach(s => { if (s && s.id) hasil.siswa[s.id] = { nama: s.nama, halaqah: s.halaqah, syahadah: normalisasiSyahadah(s.syahadah), dibuatPada: null }; });
            keObj(val.setoran).forEach(st => { if (st && st.id) { const c = Object.assign({}, st); delete c.id; if (!c.ts) c.ts = Date.now(); hasil.setoran[st.id] = c; } });
            keObj(val.tasmi).forEach(t => { if (t && t.id) { const c = Object.assign({}, t); delete c.id; if (!c.ts) c.ts = Date.now(); hasil.tasmi[t.id] = c; } });
            keObj(val.ujian).forEach(l => { if (l && l.id) { const c = Object.assign({}, l); delete c.id; if (!c.ts) c.ts = Date.now(); hasil.ujian[l.id] = c; } });
            keObj(val.pengumuman).forEach(p => {
                if (!p || !p.id) return;
                const c = Object.assign({}, p); delete c.id; if (!c.ts) c.ts = Date.now();
                if (p.pembuatRole === 'admin') hasil.pengumumanUmum[p.id] = c; else hasil.pengumumanHalaqah[p.id] = c;
            });
            if (val.pengaturan_tasmi) hasil.pengaturan.tasmi = val.pengaturan_tasmi;
            if (val.kelas6) hasil.kelas6 = val.kelas6;
            return hasil;
        }

        // Banner bila database masih kosong / belum terinisialisasi
        function tampilkanBannerKosong() {
            const wadah = document.getElementById('bannerCadangan');
            if (!wadah) return;
            const kosong = dataHalaqah.length === 0 && dataGuru.length === 0 && dataSantri.length === 0;
            const sudahLogin = !!currentUser;
            if (aturanTerkunci && !sudahLogin) {
                wadah.innerHTML = `
                    <div class="bg-rose-50 border border-rose-300 rounded-2xl p-4 text-xs text-rose-800 space-y-2">
                        <p class="font-bold">🔒 Database masih TERKUNCI oleh aturan keamanan (rules) — aplikasi belum bisa membaca/menulis apa pun.</p>
                        <p>Ini keadaan normal untuk database baru. Pembenahan 1 menit di Firebase Console:</p>
                        <p>1. Buka <strong>Firebase Console → Realtime Database → Rules</strong>.</p>
                        <p>2. Salin <strong>seluruh isi file <code>firebase-rules.json</code></strong> (ada di repository bersama aplikasi ini) lalu tempel menggantikan aturan lama.</p>
                        <p>3. Klik <strong>Publish</strong>, kemudian muat ulang halaman ini.</p>
                        <p>4. Pastikan juga <strong>Authentication → Sign-in method → Anonymous</strong> berstatus Enabled.</p>
                        <p>Setelah aturan terpasang, halaman ini otomatis menampilkan alur <strong>Pengaturan Awal</strong> (password pertama Administrator). Rincian lengkap ada di PANDUAN-DEPLOY.md.</p>
                    </div>`;
                wadah.classList.remove('hidden');
                return;
            }
            if (!kosong || sudahLogin) { wadah.classList.add('hidden'); wadah.innerHTML = ''; return; }
            const punyaCadangan = !!bacaCadanganLokal();
            const isiAwal = !terinisialisasi
                ? `
                    <p class="font-bold">🆕 Database baru terdeteksi (masih kosong) — mulai dengan Pengaturan Awal:</p>
                    <p>1. Pilih <strong>"Administrator"</strong> pada dropdown <em>Masuk Sebagai</em>.</p>
                    <p>2. Masukkan password pilihan Anda lalu tekan tombol masuk — <strong>password pertama itulah yang menjadi password Administrator</strong>.</p>
                    <p>3. Setelah masuk: buat <strong>Kelompok Halaqah</strong> → <strong>Akun Guru</strong> → <strong>Data Siswa</strong> (PIN siswa diatur saat menambahkan siswa).</p>
                    <p>Sudah punya data di aplikasi versi lama? Jalankan <strong>migrasi.html</strong> (sekali saja) — PIN/password lama tetap berlaku.</p>`
                : `
                    <p class="font-bold">📦 Database belum berisi data.</p>
                    <p>• Login sebagai Administrator untuk memulai dari nol, atau</p>
                    <p>• Jalankan <strong>migrasi.html</strong> (satu kali) untuk memindahkan data dari aplikasi versi lama.</p>
                    ${punyaCadangan ? '<button onclick="pulihkanCadanganLokal()" class="bg-amber-600 hover:bg-amber-700 text-white font-bold px-3 py-2 rounded-lg text-xs">🛡️ Pulihkan dari Cadangan Lokal Perangkat Ini</button>' : ''}`;
            wadah.innerHTML = `
                <div class="bg-amber-50 border border-amber-300 rounded-2xl p-4 text-xs text-amber-800 space-y-2">${isiAwal}</div>`;
            wadah.classList.remove('hidden');
        }

        // ---- INDIKATOR KAPASITAS DATABASE (MENU KEAMANAN ADMIN) ----

        // ---- INDIKATOR KAPASITAS DATABASE (MENU KEAMANAN ADMIN) ----
        function formatUkuranBytes(byte) {
            if (byte < 1024) return byte + ' B';
            if (byte < 1024 * 1024) return (byte / 1024).toFixed(1) + ' KB';
            if (byte < 1024 * 1024 * 1024) return (byte / (1024 * 1024)).toFixed(1) + ' MB';
            return (byte / (1024 * 1024 * 1024)).toFixed(2) + ' GB';
        }

        function renderKapasitasDatabase() {
            const wadah = document.getElementById('kapasitasDbIsi');
            if (!wadah) return;
            const dipakai = new Blob([JSON.stringify(susunPayloadCadangan())]).size;
            // Batas paket gratis (Spark) Firebase Realtime Database
            const BATAS_SIMPAN = 1024 * 1024 * 1024;             // 1 GB penyimpanan
            const BATAS_UNDUH_BULANAN = 10 * 1024 * 1024 * 1024; // 10 GB unduhan per bulan
            const BATAS_KONEKSI = 100;                           // 100 koneksi simultan
            const persen = Math.max(0.1, (dipakai / BATAS_SIMPAN) * 100);
            const ukuranSiswa = new Blob([JSON.stringify({
                s: dataSantri.reduce((o, s) => { o[s.id] = { n: s.nama, h: s.halaqah, y: s.syahadah }; return o; }, {}),
                p: dataPengumumanUmum
            })]).size;
            const ukuranGuru = new Blob([JSON.stringify({
                h: dataHalaqah, g: dataGuru, s: dataSantri,
                st: dataSetoran.length, t: dataTasmi.length, u: dataUjian.length
            })]).size;
            const warnaBar = persen >= 85 ? 'bg-rose-500' : persen >= 60 ? 'bg-amber-500' : 'bg-emerald-500';
            const teksWarna = persen >= 85 ? 'text-rose-600' : persen >= 60 ? 'text-amber-600' : 'text-emerald-700';

            wadah.innerHTML = `
                <div>
                    <div class="flex justify-between gap-2 mb-1">
                        <span class="font-bold">Penyimpanan terpakai</span>
                        <span class="font-bold ${teksWarna} whitespace-nowrap">${formatUkuranBytes(dipakai)} / 1 GB</span>
                    </div>
                    <div class="w-full bg-slate-200 rounded-full h-3 overflow-hidden">
                        <div class="${warnaBar} h-3 rounded-full" style="width: ${Math.min(100, persen).toFixed(2)}%;"></div>
                    </div>
                    <p class="text-[10px] text-slate-400 mt-0.5 text-right">${persen.toFixed(2)}% dari batas paket gratis</p>
                </div>
                <div class="bg-slate-50 border border-slate-200 rounded-lg p-2.5 space-y-1">
                    <p>📦 <strong>Batas paket gratis (Spark):</strong> 1 GB penyimpanan • ${formatUkuranBytes(BATAS_UNDUH_BULANAN)} unduhan/bulan • ${BATAS_KONEKSI} koneksi simultan.</p>
                    <p>📱 <strong>Estimasi unduhan per buka aplikasi (v3 hemat):</strong> portal siswa ± ${formatUkuranBytes(ukuranSiswa)} (datanya saja) • portal guru ± ${formatUkuranBytes(ukuranGuru)} • admin ± ${formatUkuranBytes(dipakai)}.</p>
                    <p>📁 <strong>Isi data:</strong> ${dataSantri.length} siswa • ${dataGuru.length} guru • ${dataHalaqah.length} halaqah • ${dataSetoran.length} setoran • ${dataTasmi.length} tasmi' • ${dataUjian.length} arsip ujian • ${dataPengumuman.length} pengumuman.</p>
                    <p class="text-[10px] text-slate-400 italic">Angka di atas adalah perkiraan ukuran JSON aplikasi. Pemakaian resmi terbaru ada di Firebase Console → Realtime Database → Usage.</p>
                </div>
                ${persen >= 85 ? '<p class="text-rose-600 font-bold">⚠️ Penyimpanan hampir penuh — hapus data lama (arsip setoran/tasmi/ujian) atau tingkatkan paket Firebase.</p>' : ''}
            `;
        }

        function perbaruiTampilanKapasitasJikaTerlihat() {
            const panel = document.getElementById('panelAdminAkun');
            if (panel && !panel.classList.contains('hidden')) renderKapasitasDatabase();
        }

        // =========================================================================
        // 4. LOGIKA AUTENTIKASI & LOGIN MULTI-ROLE
        // =========================================================================
        function gantiFormLogin() {
            const peran = document.getElementById('pilihPeran').value;
            document.getElementById('formSiswaContainer').classList.add('hidden');
            document.getElementById('formGuruContainer').classList.add('hidden');
            document.getElementById('formAdminContainer').classList.add('hidden');

            if (peran === 'siswa') document.getElementById('formSiswaContainer').classList.remove('hidden');
            else if (peran === 'guru') document.getElementById('formGuruContainer').classList.remove('hidden');
            else if (peran === 'admin') document.getElementById('formAdminContainer').classList.remove('hidden');
        }

        function renderDropdownLogin() {
            // Dropdown Halaqah untuk Siswa
            const selHalaqah = document.getElementById('loginHalaqahSiswa');
            if (selHalaqah) {
                const cur = selHalaqah.value;
                selHalaqah.innerHTML = dataHalaqah.map(h => `<option value="${escapeHtmlMutqin(h)}">${escapeHtmlMutqin(h)}</option>`).join('');
                if (cur && dataHalaqah.includes(cur)) selHalaqah.value = cur;
                updateDropdownSiswaLogin();
            }

            // Dropdown Nama Guru
            const selGuru = document.getElementById('loginNamaGuru');
            if (selGuru) {
                const curG = selGuru.value;
                selGuru.innerHTML = dataGuru.length
                    ? dataGuru.map(g => `<option value="${g.id}">${escapeHtmlMutqin(g.nama)} (${escapeHtmlMutqin(g.halaqah)})</option>`).join('')
                    : `<option value="">-- Belum ada akun guru --</option>`;
                if (curG) selGuru.value = curG;
            }
        }

        function updateDropdownSiswaLogin() {
            const halaqah = document.getElementById('loginHalaqahSiswa').value;
            const selSantri = document.getElementById('loginNamaSiswa');
            const filtered = dataSantri.filter(s => s.halaqah === halaqah);
            selSantri.innerHTML = filtered.length
                ? filtered.map(s => `<option value="${s.id}">${escapeHtmlMutqin(s.nama)} — ${escapeHtmlMutqin(syahadahSiswa(s))}</option>`).join('')
                : `<option value="">-- Belum ada siswa di halaqah ini --</option>`;
        }

        async function prosesLogin() {
            const peran = document.getElementById('pilihPeran').value;
            try {
                await authMod.ensureAuthSession();
            } catch (e) {
                return alert('Gagal membuka sesi Firebase Authentication.\n\nPastikan Authentication → Sign-in method → Anonymous berstatus Enabled di Firebase Console.\n\nDetail: ' + (e && e.message ? e.message : e));
            }

            if (aturanTerkunci) {
                return alert('🔒 Database masih TERKUNCI oleh aturan keamanan (rules).\n\nBuka Firebase Console → Realtime Database → Rules, tempel seluruh isi firebase-rules.json, klik Publish, lalu muat ulang halaman ini. Rincian ada di PANDUAN-DEPLOY.md.');
            }

            if (peran === 'admin') {
                const pass = document.getElementById('loginPinAdmin').value;
                if (!pass) return alert('Masukkan password Administrator.');
                let berhasil = false;
                let pertamaKali = false;
                try {
                    await authMod.masukDenganBukti('admin', 'admin', pass);
                    berhasil = true;
                } catch (err) {
                    // Database baru: password pertama yang Anda masukkan menjadi password Administrator
                    if (!terinisialisasi && await cobaInisialisasi(pass)) {
                        pertamaKali = true;
                        try { await authMod.masukDenganBukti('admin', 'admin', pass); berhasil = true; } catch (e2) { /* tetap gagal */ }
                    }
                }
                if (!berhasil) return alert(terinisialisasi ? 'Password Administrator salah!' : 'Gagal membuat password awal. Bila database pernah diatur sebelumnya, gunakan password lama; bila benar-benar baru, pastikan aturan keamanan (rules) sudah mengizinkan pengaturan awal.');
                if (pertamaKali) window.mutqinToast('✅ Password Administrator pertama berhasil dibuat. Selamat datang!');
                currentUser = { role: 'admin' };
                tampilkanView('viewAdmin', 'Administrator');
                pasangPendengarPeran('admin');
                renderSemuaAdmin();
            } else if (peran === 'guru') {
                const guruId = document.getElementById('loginNamaGuru').value;
                const pin = document.getElementById('loginPinGuru').value;
                const guru = dataGuru.find(g => g.id === guruId);
                if (!guru) return alert('Pilih nama guru terlebih dahulu.');
                try {
                    await authMod.masukDenganBukti('guru', guruId, pin);
                } catch (err) {
                    return alert('Password / PIN Guru salah!');
                }
                currentUser = { role: 'guru', data: guru };
                tampilkanView('viewGuru', `${guru.nama} (${guru.halaqah})`);
                pasangPendengarPeran('guru');
                inisialisasiUjianKenaikanGuru();
                renderSemuaGuru();
            } else if (peran === 'siswa') {
                const santriId = document.getElementById('loginNamaSiswa').value;
                const pin = document.getElementById('loginPinSiswa').value;
                const santri = dataSantri.find(s => s.id === santriId);
                if (!santri) return alert('Pilih nama siswa terlebih dahulu.');
                try {
                    await authMod.masukDenganBukti('siswa', santriId, pin);
                } catch (err) {
                    return alert('PIN / Kode Akses Siswa salah!');
                }
                currentUser = { role: 'siswa', data: santri };
                tampilkanView('viewSiswa', `${santri.nama} (${santri.halaqah})`);
                pasangPendengarPeran('siswa');
                renderDashboardSiswa();
            }
        }

        function tampilkanView(viewId, labelUser) {
            document.getElementById('viewLogin').classList.add('hidden');
            document.getElementById('viewAdmin').classList.add('hidden');
            document.getElementById('viewGuru').classList.add('hidden');
            document.getElementById('viewSiswa').classList.add('hidden');

            document.getElementById(viewId).classList.remove('hidden');
            document.getElementById('navUser').classList.remove('hidden');
            document.getElementById('labelUser').innerText = labelUser;
        }

        function keluar() {
            if (currentUser && currentUser.role === 'guru') simpanDraftUjianFirebaseSekarang(); // kirim sisa input terakhir ke database sebelum keluar
            authMod.hapusBuktiSesi(); // cabut binding peran perangkat ini (sesi berakhir)
            lepasPendengarPeran();    // hentikan listener data per peran (hemat kuota)
            currentUser = null;
            lepasPantauDraftUjianGuru(); // hentikan pantauan draft ujian guru yang keluar
            document.getElementById('loginPinAdmin').value = '';
            document.getElementById('loginPinGuru').value = '';
            document.getElementById('loginPinSiswa').value = '';
            document.getElementById('navUser').classList.add('hidden');
            document.getElementById('viewAdmin').classList.add('hidden');
            document.getElementById('viewGuru').classList.add('hidden');
            document.getElementById('viewSiswa').classList.add('hidden');
            document.getElementById('viewLogin').classList.remove('hidden');
        }

        // =========================================================================
        // 5. LOGIKA AUTO-PREDIKAT SESUAI STANDAR TAHFIDZ
        // =========================================================================
        function dapatkanPredikat(nilai) {
            const n = Number(nilai);
            if (n >= 95 && n <= 100) return {
                arab: "مُمْتَاز",
                latin: "Mumtaz",
                keterangan: "Sangat Istimewa — Hafalan sangat lancar, makhraj dan tajwid terjaga dengan sangat baik.",
                label: "مُمْتَاز — Mumtaz (Sangat Istimewa)",
                warna: "text-emerald-800 bg-emerald-50 border-emerald-300",
                badge: "bg-emerald-100 text-emerald-800 border-emerald-300"
            };
            if (n >= 90 && n <= 94) return {
                arab: "جَيِّد جداً",
                latin: "Jayyid Jiddan",
                keterangan: "Sangat Baik — Hafalan lancar dan baik, pertahankan serta terus tingkatkan muroja'ah.",
                label: "جَيِّد جداً — Jayyid Jiddan (Sangat Baik)",
                warna: "text-teal-800 bg-teal-50 border-teal-300",
                badge: "bg-teal-100 text-teal-800 border-teal-300"
            };
            if (n >= 80 && n <= 89) return {
                arab: "جَيِّد",
                latin: "Jayyid",
                keterangan: "Baik — Hafalan sudah baik, tetap semangat melancarkan bacaan di rumah.",
                label: "جَيِّد — Jayyid (Baik)",
                warna: "text-blue-800 bg-blue-50 border-blue-300",
                badge: "bg-blue-100 text-blue-800 border-blue-300"
            };
            if (n >= 75 && n <= 79) return {
                arab: "مَقْبُول",
                latin: "Maqbul",
                keterangan: "Cukup — Hafalan sudah dapat diterima, namun perlu lebih sering diulang (muroja'ah) agar semakin lancar.",
                label: "مَقْبُول — Maqbul (Cukup)",
                warna: "text-yellow-800 bg-yellow-100 border-yellow-400",
                badge: "bg-yellow-100 text-yellow-800 border-yellow-400"
            };
            if (n >= 60 && n <= 74) return {
                arab: "نَاقِص",
                latin: "Naqis",
                keterangan: "Perlu Belajar & Mengulang — Mohon bimbingan mengulang kembali hafalan di rumah agar lebih lancar pada setoran berikutnya.",
                label: "نَاقِص — Naqis (Perlu Belajar & Mengulang)",
                warna: "text-red-800 bg-red-50 border-red-300",
                badge: "bg-red-100 text-red-800 border-red-300"
            };
            return {
                arab: "مَرْدُود",
                latin: "Mardud",
                keterangan: "Perlu Mengulang Kembali — Hafalan belum siap, mari belajar dan muroja'ah bersama di rumah sebelum disetorkan kembali.",
                label: "مَرْدُود — Mardud (Perlu Mengulang Kembali)",
                warna: "text-red-800 bg-red-100 border-red-400",
                badge: "bg-red-100 text-red-800 border-red-400"
            };
        }

        function formatBadgePredikatHtml(nilai) {
            const p = dapatkanPredikat(nilai);
            return `<span class="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg border text-xs font-bold ${p.badge}">
                        <span class="font-arab text-base leading-none">${p.arab}</span>
                        <span>(${p.latin})</span>
                    </span>
                    <span class="block text-[10px] mt-1 opacity-90">${p.keterangan}</span>`;
        }

        function hitungAutoPredikat() {
            const val = document.getElementById('setoranNilai').value;
            const box = document.getElementById('previewPredikat');
            if (val === '' || isNaN(val)) {
                box.className = "p-2.5 rounded-xl bg-white border border-slate-200 text-sm font-bold text-slate-400";
                box.innerText = "Menunggu input nilai...";
                return;
            }
            const hasil = dapatkanPredikat(val);
            box.className = `p-3 rounded-xl border text-sm ${hasil.warna}`;
            box.innerHTML = `
                <div class="flex items-center justify-between gap-2">
                    <span class="font-black text-base">Nilai: ${val} (${hasil.latin})</span>
                    <span class="font-arab text-xl font-bold">${hasil.arab}</span>
                </div>
                <p class="text-[11px] font-medium mt-1 leading-snug">${hasil.keterangan}</p>
            `;
        }

        // =========================================================================
        // 6. PANEL GURU PEMBIMBING (FASE B)
        // =========================================================================
        function switchTabGuru(tab) {
            if (tab === 'surat') tab = 'input'; // Pengaturan Surat & Kop khusus administrator
            ['panelGuruInput', 'panelGuruRiwayat', 'panelGuruSantri', 'panelGuruKelompok', 'panelGuruUjian', 'panelGuruTasmi', 'panelGuruKelas6', 'panelGuruPengumuman', 'panelGuruSurat'].forEach(id => document.getElementById(id).classList.add('hidden'));
            ['tabGuruBtnInput', 'tabGuruBtnRiwayat', 'tabGuruBtnSantri', 'tabGuruBtnKelompok', 'tabGuruBtnUjian', 'tabGuruBtnTasmi', 'tabGuruBtnKelas6', 'tabGuruBtnPengumuman', 'tabGuruBtnSurat'].forEach(id => {
                document.getElementById(id).className = "px-4 py-2 rounded-xl font-medium text-slate-600 hover:bg-slate-50 text-xs sm:text-sm whitespace-nowrap transition";
            });
            document.getElementById('panelGuru' + tab.charAt(0).toUpperCase() + tab.slice(1)).classList.remove('hidden');
            document.getElementById('tabGuruBtn' + tab.charAt(0).toUpperCase() + tab.slice(1)).className = "px-4 py-2 rounded-xl font-bold text-emerald-700 bg-emerald-50 text-xs sm:text-sm whitespace-nowrap transition";
            if (tab === 'kelompok') renderTabelPembagianKelompok('guruKelompokContainer', document.getElementById('guruCariKelompok')?.value || '');
            if (tab === 'ujian') { renderTabelUjianKenaikan(); renderArsipUjian('guru'); }
            if (tab === 'tasmi') { renderPencarianTasmi('guru'); renderTasmi('guru'); renderKriteriaTasmi(); }
            if (tab === 'kelas6') renderKelas6('guru');
            if (tab === 'pengumuman') renderPengumumanGuru();
        }

        function renderSemuaGuru() {
            if (!currentUser || currentUser.role !== 'guru') return;
            const guru = currentUser.data;
            document.getElementById('guruNamaHeader').innerText = `${guru.nama} (${guru.halaqah})`;

            // Filter santri di halaqah guru ini
            const santriBimbingan = dataSantri.filter(s => s.halaqah === guru.halaqah);
            
            // Populate dropdown santri di form input setoran
            const selSantri = document.getElementById('setoranSiswaId');
            selSantri.innerHTML = santriBimbingan.length
                ? santriBimbingan.map(s => `<option value="${s.id}">${escapeHtmlMutqin(s.nama)} — ${escapeHtmlMutqin(syahadahSiswa(s))}</option>`).join('')
                : `<option value="">-- Daftarkan siswa dulu di tab Siswa Bimbingan --</option>`;

            // Render daftar santri di tab Kelola Santri
            const kataSantri = (document.getElementById('guruCariSantri')?.value || '').trim().toLowerCase();
            const santriTampil = santriBimbingan.filter(s => !kataSantri || (s.nama || '').toLowerCase().includes(kataSantri));
            const listSantriDiv = document.getElementById('listSantriGuru');
            listSantriDiv.innerHTML = santriTampil.length
                ? santriTampil.map(s => `
                    <div class="p-3.5 border border-slate-200 rounded-xl bg-slate-50 space-y-2 text-xs kartu-masuk">
                        <div>
                            <strong class="text-slate-800 text-sm block">${escapeHtmlMutqin(s.nama)}</strong>
                            <div class="mt-1">${badgeSyahadahHtml(syahadahSiswa(s))}</div>
                            <span class="text-slate-500 block mt-1">PIN Akses: <code class="bg-white px-1.5 py-0.5 rounded border font-bold text-emerald-700">•••••</code> <span class="text-[10px] text-slate-400">(tersimpan ter-hash — ubah/reset lewat tombol Edit)</span></span>
                        </div>
                        <div class="flex items-center flex-wrap gap-2 border-t border-slate-200 pt-2">
                            <button onclick="bukaModalInfoSiswa('${s.id}')" class="text-emerald-700 font-bold hover:underline">Info</button>
                            <button onclick="bukaModalEditSiswa('${s.id}')" class="text-blue-600 font-bold hover:underline">Edit</button>
                            <button onclick="hapusSantri('${s.id}')" class="text-red-500 font-bold hover:underline">Hapus</button>
                        </div>
                    </div>
                `).join('')
                : `<p class="text-xs text-slate-400 italic">${santriBimbingan.length ? 'Nama siswa yang dicari tidak ditemukan.' : 'Belum ada siswa di kelompok halaqah ini.'}</p>`;

            renderTabelPembagianKelompok('guruKelompokContainer', document.getElementById('guruCariKelompok')?.value || '');
            renderPengumumanGuru();
            renderTasmi('guru');
            renderArsipUjian('guru');
            renderTabelUjianKenaikan();
            renderKelas6('guru');
            // Render tabel riwayat setoran halaqah guru ini
            const setoranHalaqah = dataSetoran.filter(st => st.halaqah === guru.halaqah);
            const tbody = document.getElementById('tbodySetoranGuru');
            tbody.innerHTML = setoranHalaqah.length
                ? setoranHalaqah.map(st => `
                    <tr class="hover:bg-slate-50">
                        <td class="p-3 text-slate-500 whitespace-nowrap">${st.tanggal}</td>
                        <td class="p-3 font-bold text-slate-800">${escapeHtmlMutqin(st.santriNama)}</td>
                        <td class="p-3"><span class="px-2 py-0.5 rounded-full text-[10px] font-bold ${st.jenis === 'Ziyadah' ? 'bg-emerald-100 text-emerald-800' : 'bg-blue-100 text-blue-800'}">${st.jenis}</span></td>
                        <td class="p-3 font-semibold text-slate-700">${bersihNomorSurah(st.surah)} : Ayat ${st.ayatDari}-${st.ayatSampai}</td>
                        <td class="p-3 min-w-[200px]">
                            <div class="font-black text-slate-800 mb-1">Nilai: ${st.nilai}</div>
                            ${formatBadgePredikatHtml(st.nilai)}
                        </td>
                        <td class="p-3 text-slate-600 italic">${escapeHtmlMutqin(st.catatan || '-')}</td>
                        <td class="p-3 text-center">
                            ${st.validasi_ortu
                                ? `<span class="inline-flex items-center gap-1 bg-emerald-100 text-emerald-800 font-bold px-2.5 py-1 rounded-full text-[11px]">✅ Sudah Divalidasi</span>`
                                : `<span class="inline-flex items-center gap-1 bg-amber-100 text-amber-800 font-semibold px-2.5 py-1 rounded-full text-[11px]">⏳ Menunggu Ortu</span>`
                            }
                        </td>
                        <td class="p-3 text-center">
                            <button onclick="hapusSetoran('${st.id}')" class="text-red-500 hover:underline font-semibold">Hapus</button>
                        </td>
                    </tr>
                `).join('')
                : `<tr><td colspan="8" class="p-4 text-center text-slate-400 italic">Belum ada data setoran hafalan.</td></tr>`;
        }

        // Submit Setoran Baru oleh Guru
        document.getElementById('formInputSetoran').onsubmit = function(e) {
            e.preventDefault();
            const guru = currentUser.data;
            const santriId = document.getElementById('setoranSiswaId').value;
            const santri = dataSantri.find(s => s.id === santriId);
            if (!santri) return alert('Pilih siswa terlebih dahulu!');

            const jenis = document.getElementById('setoranJenis').value;
            const surahInput = bersihNomorSurah(document.getElementById('setoranSurah').value);
            const surahCocok = DAFTAR_114_SURAH.find(namaSurah => namaSurah.toLowerCase() === surahInput.toLowerCase());
            if (!surahCocok) return alert('Nama surat tidak ditemukan. Silakan ketik lalu pilih dari daftar 114 surah yang muncul.');
            const surah = surahCocok;
            const ayatDari = document.getElementById('setoranAyatDari').value;
            const ayatSampai = document.getElementById('setoranAyatSampai').value;
            const nilai = Number(document.getElementById('setoranNilai').value);
            const predikatObj = dapatkanPredikat(nilai);
            const catatanInput = document.getElementById('setoranCatatan').value.trim();
            const catatan = catatanInput || TEMPLATE_CATATAN_SETORAN;

            const setoranBaru = {
                id: 'st_' + Date.now(),
                tanggal: new Date().toLocaleDateString('id-ID', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }),
                santriId: santri.id,
                santriNama: santri.nama,
                halaqah: guru.halaqah,
                guruId: guru.id,
                guruNama: guru.nama,
                jenis: jenis,
                surah: surah,
                ayatDari: ayatDari,
                ayatSampai: ayatSampai,
                nilai: nilai,
                predikat: predikatObj.label,
                catatan: catatan,
                validasi_ortu: false // Status awal sesuai Fase B
            };

            simpanSetoranBaru(setoranBaru);
            dataSetoran.unshift(setoranBaru);
            this.reset();
            document.getElementById('setoranCatatan').value = TEMPLATE_CATATAN_SETORAN;
            hitungAutoPredikat();
            alert('✅ Alhamdulillah, setoran berhasil disimpan dan terkirim ke akun Orang Tua!');
            switchTabGuru('riwayat');
        };

        // Dropdown surah fleksibel: muncul DI BAWAH input, otomatis pindah KE ATAS bila ruang
        // bawah sempit (input dekat tepi bawah layar) — menyesuaikan kondisi layar laptop/tab/HP.
        function posisiDropdownFleksibel(inputEl, dropdown) {
            const tinggiMenu = Math.min(dropdown.scrollHeight || 224, 224);
            const rect = inputEl.getBoundingClientRect();
            const ruangBawah = window.innerHeight - rect.bottom;
            const ruangAtas = rect.top;
            const diAtas = (ruangBawah < tinggiMenu + 12) && (ruangAtas > ruangBawah);
            if (diAtas) {
                dropdown.style.top = 'auto';
                dropdown.style.bottom = '100%';
                dropdown.style.marginTop = '0';
                dropdown.style.marginBottom = '4px';
            } else {
                dropdown.style.top = '100%';
                dropdown.style.bottom = 'auto';
                dropdown.style.marginTop = '4px';
                dropdown.style.marginBottom = '0';
            }
        }

        // ---- INPUT SETORAN: KETIK NAMA SURAT, MUNCUL DROPDOWN SURAT YANG SESUAI ----
        function tampilkanDropdownSurahSetoran(inputEl) {
            const dropdown = document.getElementById('dropdownSurahSetoran');
            if (!dropdown) return;

            const keyword = bersihNomorSurah(inputEl.value).toLowerCase().trim();
            const hasilFilter = keyword === ''
                ? DAFTAR_114_SURAH
                : DAFTAR_114_SURAH.filter(namaSurah => namaSurah.toLowerCase().includes(keyword));

            if (!hasilFilter.length) {
                dropdown.classList.add('hidden');
                return;
            }

            dropdown.innerHTML = hasilFilter.map(namaSurah => `
                <div onmousedown="event.preventDefault(); pilihSurahSetoran(this.getAttribute('data-surah'))" ontouchstart="event.preventDefault(); pilihSurahSetoran(this.getAttribute('data-surah'))" data-surah="${escapeHtmlMutqin(namaSurah)}" class="px-3 py-2 text-xs hover:bg-emerald-50 hover:text-emerald-800 cursor-pointer border-b border-slate-100 last:border-b-0">${namaSurah}</div>
            `).join('');

            dropdown.classList.remove('hidden');
            posisiDropdownFleksibel(inputEl, dropdown);

            // Sembunyikan dropdown saat klik di luar
            const closeDropdown = (e) => {
                if (!inputEl.contains(e.target) && !dropdown.contains(e.target)) {
                    dropdown.classList.add('hidden');
                    document.removeEventListener('click', closeDropdown);
                    document.removeEventListener('touchstart', closeDropdown);
                }
            };
            setTimeout(() => {
                document.addEventListener('click', closeDropdown);
                document.addEventListener('touchstart', closeDropdown);
            }, 0);
        }

        function pilihSurahSetoran(namaSurah) {
            const inputSurah = document.getElementById('setoranSurah');
            if (inputSurah) inputSurah.value = bersihNomorSurah(namaSurah);
            const dropdown = document.getElementById('dropdownSurahSetoran');
            if (dropdown) dropdown.classList.add('hidden');
        }

        // Guru Tambah Santri
        document.getElementById('formGuruTambahSantri').onsubmit = function(e) {
            e.preventDefault();
            const guru = currentUser.data;
            const nama = document.getElementById('guruInputNamaSantri').value.trim();
            const pin = document.getElementById('guruInputPinSantri').value.trim();
            const syahadah = normalisasiSyahadah(document.getElementById('guruInputSyahadahSantri').value);

            simpanSantriBaru({
                id: 's_' + Date.now(),
                nama: nama,
                halaqah: guru.halaqah,
                syahadah: syahadah
            }, pin);
            this.reset();
            isiDropdownSyahadahStatis();
            alert('Siswa berhasil ditambahkan ke halaqah Anda!');
        };

        function hapusSantri(id) {
            if (confirm('Hapus data siswa ini?')) {
                hapusSiswaDb([id]);
            }
        }

        function hapusSetoran(id) {
            if (confirm('Hapus catatan setoran ini?')) {
                hapusSetoranDb([id]);
            }
        }

        // =========================================================================
        // 7. PANEL SISWA & VALIDASI ORANG TUA (FASE C)
        // =========================================================================
        function renderDashboardSiswa() {
            if (!currentUser || currentUser.role !== 'siswa') return;
            const santriTerbaru = dataSantri.find(s => s.id === currentUser.data.id) || currentUser.data;
            currentUser.data = santriTerbaru;
            const santri = santriTerbaru;
            const guruObj = dataGuru.find(g => g.halaqah === santri.halaqah);

            document.getElementById('profilSiswaNama').innerText = santri.nama;
            document.getElementById('profilSiswaHalaqah').innerText = santri.halaqah;
            document.getElementById('profilSiswaGuru').innerText = guruObj ? guruObj.nama : '-';
            document.getElementById('profilSiswaSyahadah').innerText = syahadahSiswa(santri);

            renderPengumumanSiswa();
            renderRiwayatUjianSiswa(santri.id);

            const riwayat = dataSetoran.filter(st => st.santriId === santri.id);
            const belumValidasi = riwayat.filter(st => !st.validasi_ortu).length;

            document.getElementById('siswaTotalSetoran').innerText = riwayat.length;
            document.getElementById('siswaBelumValidasi').innerText = belumValidasi;

            const container = document.getElementById('listSetoranSiswa');
            if (!riwayat.length) {
                container.innerHTML = `<p class="text-xs text-slate-400 italic text-center py-6 bg-slate-50 rounded-xl">Belum ada riwayat setoran hafalan untuk ananda ${escapeHtmlMutqin(santri.nama)}.</p>`;
                return;
            }

            container.innerHTML = riwayat.map(st => `
                <div class="p-4 rounded-2xl border ${st.validasi_ortu ? 'border-emerald-200 bg-emerald-50/30' : 'border-amber-300 bg-amber-50/40'} flex flex-col sm:flex-row justify-between items-start sm:items-center gap-4">
                    <div class="space-y-1.5">
                        <div class="flex flex-wrap items-center gap-2">
                            <span class="text-[11px] text-slate-500 font-medium">📅 ${st.tanggal}</span>
                            <span class="px-2.5 py-0.5 rounded-full text-[10px] font-bold ${st.jenis === 'Ziyadah' ? 'bg-emerald-600 text-white' : 'bg-blue-600 text-white'}">${st.jenis}</span>
                            ${(() => {
                                const p = dapatkanPredikat(st.nilai);
                                return `<span class="px-3 py-1 rounded-xl text-xs font-bold border ${p.badge} inline-flex items-center gap-1.5">
                                            <span>Nilai: ${st.nilai}</span>
                                            <span>•</span>
                                            <span class="font-arab text-base leading-none">${p.arab}</span>
                                            <span>(${p.latin})</span>
                                        </span>`;
                            })()}
                        </div>
                        <h4 class="text-base font-black text-slate-800">${bersihNomorSurah(st.surah)} — Ayat ${st.ayatDari} s/d ${st.ayatSampai}</h4>
                        ${(() => {
                            const p = dapatkanPredikat(st.nilai);
                            return `<div class="text-xs px-3 py-2 rounded-xl border ${p.warna} font-medium">
                                        <strong>Keterangan Predikat (<span class="font-arab text-sm">${p.arab}</span> / ${p.latin}):</strong> ${p.keterangan}
                                    </div>`;
                        })()}
                        <p class="text-xs text-slate-600 bg-white p-2.5 rounded-xl border border-slate-100">
                            <strong class="text-emerald-700">Catatan Ustadz/Ustadzah:</strong> "${escapeHtmlMutqin(st.catatan || TEMPLATE_CATATAN_SETORAN)}"
                        </p>
                    </div>

                    <div class="w-full sm:w-auto flex-shrink-0">
                        ${st.validasi_ortu
                            ? `<div class="bg-emerald-600 text-white px-4 py-2.5 rounded-xl text-xs font-bold text-center shadow-sm flex items-center justify-center gap-1.5">
                                <span>✅ Sudah Divalidasi Orang Tua</span>
                               </div>`
                            : `<button onclick="validasiSetoranOrtu('${st.id}')" class="w-full sm:w-auto bg-amber-500 hover:bg-amber-600 text-white px-4 py-2.5 rounded-xl text-xs font-bold shadow-md transition flex items-center justify-center gap-1.5">
                                <span>☑️ Klik Validasi Orang Tua</span>
                               </button>`
                        }
                    </div>
                </div>
            `).join('');
        }

        function renderRiwayatUjianSiswa(santriId) {
            const wadahUjian = document.getElementById('listRiwayatUjianSiswa');
            const wadahTasmi = document.getElementById('listRiwayatTasmiSiswa');
            if (!wadahUjian || !wadahTasmi) return;

            const ujianSiswa = (currentUser && currentUser.role === 'siswa')
                ? dataHasilUjianSiswa
                : (() => {
                    const hasil = [];
                    dataUjian.forEach(lembar => {
                        (lembar.baris || []).forEach(b => {
                            if (b.santriId === santriId) hasil.push({ lembar: lembar, baris: b });
                        });
                    });
                    return hasil;
                })();

            wadahUjian.innerHTML = ujianSiswa.length
                ? `<h4 class="text-xs font-bold text-slate-600 uppercase">Hasil Ujian Kenaikan</h4>` + ujianSiswa.map(item => {
                    const b = item.baris;
                    const rata = hitungRataUjianSiswa(b.daftarSurat);
                    return `
                        <div class="p-3.5 rounded-xl border border-slate-200 bg-slate-50 space-y-1.5">
                            <div class="flex flex-wrap items-center gap-2 text-[11px]">
                                <span class="font-bold text-slate-700">📅 ${escapeHtmlMutqin(item.lembar.tempatTanggal || item.lembar.tanggalSimpan || '-')}</span>
                                ${badgeSyahadahHtml(b.syahadahAwal)}
                                <span class="text-slate-400">→</span>
                                ${badgeSyahadahHtml(b.syahadahBaru || b.syahadahAwal)}
                                <span class="px-2 py-0.5 rounded-full text-[10px] font-bold ${b.status === 'Naik' ? 'bg-emerald-600 text-white' : b.status === 'Menetap' ? 'bg-amber-500 text-white' : 'bg-slate-300 text-slate-700'}">${escapeHtmlMutqin(b.status || 'Belum ditentukan')}</span>
                            </div>
                            <p class="text-[11px] text-slate-600">Penguji: <strong>${escapeHtmlMutqin(item.lembar.penguji || '-')}</strong> • Pengampu: <strong>${escapeHtmlMutqin(item.lembar.pengampu || '-')}</strong>${item.lembar.tampilRata && rata !== null ? ` • Rata-rata: <strong>${rata}</strong>` : ''}</p>
                            <div class="flex flex-wrap gap-1.5">
                                ${(b.daftarSurat || []).filter(x => x.surat || x.nilai !== '').map(x => `<span class="text-[10px] bg-white border border-slate-200 rounded-lg px-2 py-0.5">${escapeHtmlMutqin(bersihNomorSurah(x.surat) || '-')} : <strong>${escapeHtmlMutqin(x.nilai === '' ? '-' : x.nilai)}</strong></span>`).join('')}
                            </div>
                        </div>
                    `;
                }).join('')
                : `<p class="text-xs text-slate-400 italic">Belum ada arsip hasil ujian kenaikan.</p>`;

            const tasmiSiswa = dataTasmi.filter(t => t.santriId === santriId);
            wadahTasmi.innerHTML = tasmiSiswa.length
                ? `<h4 class="text-xs font-bold text-slate-600 uppercase pt-2">Riwayat Tasmi' Sekali Duduk</h4>` + tasmiSiswa.map(t => {
                    const nilaiAkhir = hitungNilaiTasmi(t);
                    const p = nilaiAkhir !== null ? dapatkanPredikat(nilaiAkhir) : null;
                    return `
                        <div class="p-3.5 rounded-xl border border-emerald-200 bg-emerald-50/40 space-y-1.5">
                            <div class="flex flex-wrap items-center gap-2 text-[11px]">
                                <span class="font-bold text-emerald-800">🎙️ ${escapeHtmlMutqin(t.juz || '-')}</span>
                                <span class="text-slate-500">📅 ${escapeHtmlMutqin(t.tanggalUji || t.tanggalDaftar || '-')}</span>
                                <span class="px-2 py-0.5 rounded-full text-[10px] font-bold ${t.status === 'Selesai' ? 'bg-emerald-600 text-white' : t.status === 'Diuji' ? 'bg-blue-600 text-white' : 'bg-amber-500 text-white'}">${escapeHtmlMutqin(t.status)}</span>
                            </div>
                            ${p ? `<div class="text-xs">Nilai Akhir: <strong>${nilaiAkhir}</strong> — <span class="font-arab text-sm">${p.arab}</span> (${p.latin})</div>` : `<div class="text-xs text-slate-500 italic">Menunggu penilaian penguji.</div>`}
                            ${t.catatan ? `<p class="text-[11px] text-slate-600">Catatan: ${escapeHtmlMutqin(t.catatan)}</p>` : ''}
                        </div>
                    `;
                }).join('')
                : `<p class="text-xs text-slate-400 italic">Belum ada riwayat tasmi'.</p>`;
        }

        function validasiSetoranOrtu(setoranId) {
            const idx = dataSetoran.findIndex(st => st.id === setoranId);
            if (idx !== -1) {
                dataSetoran[idx].validasi_ortu = true;
                validasiSetoranDb(setoranId);
                alert('✅ Terima kasih Ayah/Bunda! Status validasi telah terkirim secara real-time ke Guru Pembimbing.');
            }
        }

        // =========================================================================
        // 8. PANEL ADMINISTRATOR (FASE A & D)
        // =========================================================================
        function switchTabAdmin(tab) {
            ['panelAdminMonitoring', 'panelAdminHalaqah', 'panelAdminGuru', 'panelAdminSantri', 'panelAdminKelompok', 'panelAdminTasmi', 'panelAdminKelas6', 'panelAdminUjian', 'panelAdminPengumuman', 'panelAdminAkun', 'panelAdminSurat'].forEach(id => document.getElementById(id).classList.add('hidden'));
            ['tabAdminBtnMonitoring', 'tabAdminBtnHalaqah', 'tabAdminBtnGuru', 'tabAdminBtnSantri', 'tabAdminBtnKelompok', 'tabAdminBtnTasmi', 'tabAdminBtnKelas6', 'tabAdminBtnUjian', 'tabAdminBtnPengumuman', 'tabAdminBtnAkun', 'tabAdminBtnSurat'].forEach(id => {
                document.getElementById(id).className = "px-4 py-2 rounded-xl font-medium text-slate-600 hover:bg-slate-50 text-xs sm:text-sm whitespace-nowrap transition";
            });
            document.getElementById('panelAdmin' + tab.charAt(0).toUpperCase() + tab.slice(1)).classList.remove('hidden');
            document.getElementById('tabAdminBtn' + tab.charAt(0).toUpperCase() + tab.slice(1)).className = "px-4 py-2 rounded-xl font-bold text-emerald-700 bg-emerald-50 text-xs sm:text-sm whitespace-nowrap transition";
            if (tab === 'kelompok') renderTabelPembagianKelompok('adminKelompokContainer', document.getElementById('adminCariKelompok')?.value || '');
            if (tab === 'santri') renderTabelAdminSantri();
            if (tab === 'tasmi') { renderPencarianTasmi('admin'); renderTasmi('admin'); renderKriteriaTasmi(); }
            if (tab === 'kelas6') renderKelas6('admin');
            if (tab === 'ujian') renderArsipUjian('admin');
            if (tab === 'pengumuman') renderPengumumanAdmin();
            if (tab === 'akun') renderKapasitasDatabase();
            if (tab === 'surat') pindahkanMenuSurat('Admin');
        }

        function renderSemuaAdmin() {
            if (!currentUser || currentUser.role !== 'admin') return;

            // Update statistik
            document.getElementById('adminStatHalaqah').innerText = dataHalaqah.length;
            document.getElementById('adminStatGuru').innerText = dataGuru.length;
            document.getElementById('adminStatSantri').innerText = dataSantri.length;
            document.getElementById('adminStatSetoran').innerText = dataSetoran.length;

            // Populate dropdown halaqah di admin (dengan panduan bila masih kosong)
            const opsiHalaqah = dataHalaqah.length
                ? dataHalaqah.map(h => `<option value="${escapeHtmlMutqin(h)}">${escapeHtmlMutqin(h)}</option>`).join('')
                : '<option value="">-- Belum ada halaqah: buat dahulu di tab "Kelompok Halaqah" --</option>';
            document.getElementById('adminHalaqahGuru').innerHTML = opsiHalaqah;
            document.getElementById('adminHalaqahSantri').innerHTML = opsiHalaqah;

            const filterSel = document.getElementById('adminFilterHalaqah');
            const curFilter = filterSel.value;
            filterSel.innerHTML = `<option value="SEMUA">-- Semua Halaqah --</option>` + opsiHalaqah;
            if (curFilter) filterSel.value = curFilter;

            const filterSantriSel = document.getElementById('adminFilterSantriHalaqah');
            if (filterSantriSel) {
                const curFilterSantri = filterSantriSel.value;
                filterSantriSel.innerHTML = `<option value="SEMUA">-- Semua Halaqah --</option>` + opsiHalaqah;
                if (curFilterSantri) filterSantriSel.value = curFilterSantri;
            }

            const filterSyahadahSel = document.getElementById('adminFilterSantriSyahadah');
            if (filterSyahadahSel) {
                const curSyahadah = filterSyahadahSel.value;
                filterSyahadahSel.innerHTML = `<option value="SEMUA">-- Semua Syahadah --</option>` + DAFTAR_SYAHADAH.map(s => `<option value="${s}">${s}</option>`).join('');
                if (curSyahadah) filterSyahadahSel.value = curSyahadah;
            }

            // Render List Halaqah (nomor kelompok & ruang bisa diedit)
            renderDaftarHalaqahAdmin();

            // Render List Guru (dengan pencarian & tombol edit)
            renderDaftarGuruAdmin();

            // Render Tabel Santri (dengan filter, pencarian & ceklis massal)
            renderTabelAdminSantri();

            renderAdminMonitoring();
            renderTabelPembagianKelompok('adminKelompokContainer', document.getElementById('adminCariKelompok')?.value || '');
            renderTasmi('admin');
            renderArsipUjian('admin');
            renderPengumumanAdmin();
            renderKelas6('admin');
        }

        // ---- DATA SISWA: FILTER, CARI NAMA, CEKLIS & HAPUS MASSAL ----
        function daftarSantriTerfilterAdmin() {
            const kata = (document.getElementById('adminCariSantri')?.value || '').trim().toLowerCase();
            const halaqah = document.getElementById('adminFilterSantriHalaqah')?.value || 'SEMUA';
            const syahadah = document.getElementById('adminFilterSantriSyahadah')?.value || 'SEMUA';
            const urut = document.getElementById('adminUrutSantri')?.value || 'nama';

            let hasil = dataSantri.filter(s => {
                const cocokNama = !kata || (s.nama || '').toLowerCase().includes(kata);
                const cocokHalaqah = halaqah === 'SEMUA' || s.halaqah === halaqah;
                const cocokSyahadah = syahadah === 'SEMUA' || syahadahSiswa(s) === syahadah;
                return cocokNama && cocokHalaqah && cocokSyahadah;
            });

            if (urut === 'nama') hasil = hasil.slice().sort((a, b) => (a.nama || '').localeCompare(b.nama || '', 'id'));
            else if (urut === 'halaqah') hasil = hasil.slice().sort((a, b) => (a.halaqah || '').localeCompare(b.halaqah || '', 'id') || (a.nama || '').localeCompare(b.nama || '', 'id'));
            else if (urut === 'syahadah') hasil = hasil.slice().sort((a, b) => DAFTAR_SYAHADAH.indexOf(syahadahSiswa(a)) - DAFTAR_SYAHADAH.indexOf(syahadahSiswa(b)) || (a.nama || '').localeCompare(b.nama || '', 'id'));
            else hasil = hasil.slice().reverse();

            return hasil;
        }

        function renderTabelAdminSantri() {
            const tbody = document.getElementById('tbodyAdminSantri');
            if (!tbody) return;
            const daftar = daftarSantriTerfilterAdmin();
            const checkAll = document.getElementById('checkAllSantri');
            if (checkAll) checkAll.checked = false;

            tbody.innerHTML = daftar.length
                ? daftar.map((s, idx) => `
                    <tr class="hover:bg-slate-50">
                        <td class="p-2.5 text-center">
                            <input type="checkbox" value="${s.id}" onchange="updateJumlahTerpilihSantri()" class="chk-santri rounded border-slate-300 text-emerald-600 focus:ring-emerald-500 cursor-pointer">
                        </td>
                        <td class="p-2.5">${idx + 1}</td>
                        <td class="p-2.5 font-bold text-slate-800">${escapeHtmlMutqin(s.nama)}</td>
                        <td class="p-2.5">${escapeHtmlMutqin(s.halaqah)}</td>
                        <td class="p-2.5">${badgeSyahadahHtml(syahadahSiswa(s))}</td>
                        <td class="p-2.5"><code class="bg-slate-100 px-2 py-0.5 rounded font-bold text-emerald-700">•••••</code> <span class="text-[10px] text-slate-400">ter-hash</span></td>
                        <td class="p-2.5 text-center space-x-2 whitespace-nowrap">
                            <button onclick="bukaModalInfoSiswa('${s.id}')" class="text-emerald-700 font-semibold hover:underline">Info</button>
                            <button onclick="bukaModalEditSiswa('${s.id}')" class="text-blue-600 font-semibold hover:underline">Edit</button>
                            <button onclick="hapusSantri('${s.id}')" class="text-red-500 font-semibold hover:underline">Hapus</button>
                        </td>
                    </tr>
                `).join('')
                : `<tr><td colspan="7" class="p-4 text-center text-slate-400 italic">Tidak ada siswa yang cocok dengan pencarian / filter.</td></tr>`;

            const infoTampil = document.getElementById('infoJumlahSantriTampil');
            const infoTotal = document.getElementById('infoJumlahSantriTotal');
            if (infoTampil) infoTampil.innerText = daftar.length;
            if (infoTotal) infoTotal.innerText = dataSantri.length;
            updateJumlahTerpilihSantri();
        }

        function toggleSemuaSantri(source) {
            document.querySelectorAll('.chk-santri').forEach(cb => cb.checked = source.checked);
            updateJumlahTerpilihSantri();
        }

        function updateJumlahTerpilihSantri() {
            const badge = document.getElementById('jumlahTerpilihSantri');
            if (badge) badge.innerText = document.querySelectorAll('.chk-santri:checked').length;
        }

        function hapusSantriTerpilihAdmin() {
            const terpilih = Array.from(document.querySelectorAll('.chk-santri:checked')).map(cb => cb.value);
            if (!terpilih.length) return alert('Centang minimal satu siswa yang ingin dihapus!');
            if (confirm(`Yakin ingin menghapus ${terpilih.length} data siswa terpilih?`)) {
                hapusSiswaDb(terpilih);
                renderTabelAdminSantri();
                alert(`✅ ${terpilih.length} data siswa berhasil dihapus.`);
            }
        }

        function renderAdminMonitoring() {
            const filterVal = document.getElementById('adminFilterHalaqah').value;
            const filterNama = (document.getElementById('adminFilterNama')?.value || '').trim().toLowerCase();
            const filtered = dataSetoran.filter(st => {
                const matchHalaqah = filterVal === 'SEMUA' || st.halaqah === filterVal;
                const matchNama = !filterNama || (st.santriNama || '').toLowerCase().includes(filterNama);
                return matchHalaqah && matchNama;
            });
            const tbody = document.getElementById('tbodyAdminMonitoring');
            const checkAll = document.getElementById('checkAllMonitoring');
            if (checkAll) checkAll.checked = false;

            tbody.innerHTML = filtered.length
                ? filtered.map(st => `
                    <tr class="hover:bg-slate-50">
                        <td class="p-3 text-center">
                            <input type="checkbox" value="${st.id}" onchange="updateJumlahTerpilihMonitoring()" class="chk-monitoring rounded border-slate-300 text-emerald-600 focus:ring-emerald-500 cursor-pointer">
                        </td>
                        <td class="p-3 text-slate-500 whitespace-nowrap">${st.tanggal}</td>
                        <td class="p-3 font-semibold text-emerald-700">${escapeHtmlMutqin(st.halaqah)}</td>
                        <td class="p-3 font-bold text-slate-800">${escapeHtmlMutqin(st.santriNama)}</td>
                        <td class="p-3 text-slate-600">${escapeHtmlMutqin(st.guruNama)}</td>
                        <td class="p-3"><span class="px-2 py-0.5 rounded-full text-[10px] font-bold ${st.jenis === 'Ziyadah' ? 'bg-emerald-100 text-emerald-800' : 'bg-blue-100 text-blue-800'}">${st.jenis}</span></td>
                        <td class="p-3 font-semibold">${bersihNomorSurah(st.surah)} : ${st.ayatDari}-${st.ayatSampai}</td>
                        <td class="p-3 min-w-[200px]">
                            <div class="font-black text-slate-800 mb-1">Nilai: ${st.nilai}</div>
                            ${formatBadgePredikatHtml(st.nilai)}
                        </td>
                        <td class="p-3 text-center">
                            ${st.validasi_ortu
                                ? `<span class="bg-emerald-100 text-emerald-800 font-bold px-2.5 py-1 rounded-full text-[11px]">✅ Tervalidasi</span>`
                                : `<span class="bg-amber-100 text-amber-800 font-semibold px-2.5 py-1 rounded-full text-[11px]">⏳ Belum</span>`
                            }
                        </td>
                        <td class="p-3 text-center">
                            <button onclick="hapusSetoran('${st.id}')" class="text-red-500 hover:underline font-semibold">Hapus</button>
                        </td>
                    </tr>
                `).join('')
                : `<tr><td colspan="10" class="p-4 text-center text-slate-400 italic">Tidak ada data setoran hafalan yang sesuai filter.</td></tr>`;
            updateJumlahTerpilihMonitoring();
        }

        function toggleSemuaMonitoring(source) {
            const checkboxes = document.querySelectorAll('.chk-monitoring');
            checkboxes.forEach(cb => cb.checked = source.checked);
            updateJumlahTerpilihMonitoring();
        }

        function updateJumlahTerpilihMonitoring() {
            const checked = document.querySelectorAll('.chk-monitoring:checked');
            const badge = document.getElementById('jumlahTerpilihMonitoring');
            if (badge) badge.innerText = checked.length;
        }

        function hapusSetoranTerpilihAdmin() {
            const checked = Array.from(document.querySelectorAll('.chk-monitoring:checked')).map(cb => cb.value);
            if (!checked.length) return alert('Tandai minimal satu data setoran yang ingin dihapus!');
            if (confirm(`Yakin ingin menghapus ${checked.length} data setoran terpilih?`)) {
                hapusSetoranDb(checked);
                alert(`✅ ${checked.length} data setoran berhasil dihapus.`);
            }
        }

        // ---- KELOMPOK HALAQAH: NOMOR KELOMPOK & RUANG BISA DIEDIT ----
        function infoHalaqah(nama, urutanDefault) {
            const info = dataInfoHalaqah[nama] || {};
            const nomor = (info.nomor !== undefined && info.nomor !== null && info.nomor !== '') ? Number(info.nomor) : (urutanDefault + 1);
            return { nomor: isNaN(nomor) ? urutanDefault + 1 : nomor, ruang: info.ruang || '' };
        }

        function renderDaftarHalaqahAdmin() {
            const wadah = document.getElementById('adminListHalaqah');
            if (!wadah) return;
            const kata = (document.getElementById('adminCariHalaqah')?.value || '').trim().toLowerCase();
            const daftarTampil = dataHalaqah.filter(h => !kata || (h || '').toLowerCase().includes(kata));
            wadah.innerHTML = daftarTampil.length
                ? daftarTampil.map((h, idx) => {
                    const info = infoHalaqah(h, idx);
                    const jumlahSiswa = dataSantri.filter(s => s.halaqah === h).length;
                    const namaGuru = dataGuru.filter(g => g.halaqah === h).map(g => g.nama).join(', ') || 'Belum ditentukan';
                    const namaAman = encodeURIComponent(h).replace(/'/g, '%27');
                    return `
                        <div class="p-3.5 border border-slate-200 rounded-xl bg-slate-50 space-y-2.5">
                            <div class="flex justify-between items-start gap-2">
                                <div class="min-w-0">
                                    <strong class="text-slate-800 text-sm block truncate">${escapeHtmlMutqin(h)}</strong>
                                    <span class="text-[11px] text-slate-500">${jumlahSiswa} siswa • ${escapeHtmlMutqin(namaGuru)}</span>
                                </div>
                                <div class="flex items-center gap-3 flex-shrink-0 text-xs">
                                    <button onclick="bukaModalEditHalaqah('${namaAman}')" class="text-blue-600 font-bold hover:underline">Edit</button>
                                    <button onclick="adminHapusHalaqah('${encodeURIComponent(h)}')" class="text-red-500 font-bold hover:underline">Hapus</button>
                                </div>
                            </div>
                            <div class="grid grid-cols-3 gap-2">
                                <div>
                                    <label class="block text-[10px] font-bold uppercase text-slate-500 mb-1">Kelompok Ke</label>
                                    <input type="number" min="1" value="${info.nomor}" onchange="adminUbahNomorHalaqah('${encodeURIComponent(h)}', this.value)" class="w-full border border-slate-300 rounded-lg px-2 py-1.5 text-xs bg-white font-bold text-emerald-700 focus:ring-2 focus:ring-emerald-500 outline-none">
                                </div>
                                <div class="col-span-2">
                                    <label class="block text-[10px] font-bold uppercase text-slate-500 mb-1">Ruang / Tempat</label>
                                    <input type="text" value="${escapeHtmlMutqin(info.ruang)}" onchange="adminUbahRuangHalaqah('${encodeURIComponent(h)}', this.value)" placeholder="Contoh: Ruang 1 / Aula Utara" class="w-full border border-slate-300 rounded-lg px-2 py-1.5 text-xs bg-white focus:ring-2 focus:ring-emerald-500 outline-none">
                                </div>
                            </div>
                        </div>
                    `;
                }).join('')
                : `<p class="text-xs text-slate-400 italic col-span-full">${dataHalaqah.length ? 'Nama kelompok halaqah yang dicari tidak ditemukan.' : 'Belum ada kelompok halaqah terdaftar.'}</p>`;
        }

        function adminUbahNomorHalaqah(namaEncoded, nilai) {
            const nama = decodeURIComponent(namaEncoded);
            const angka = parseInt(nilai, 10);
            if (!dataInfoHalaqah[nama]) dataInfoHalaqah[nama] = {};
            dataInfoHalaqah[nama].nomor = isNaN(angka) || angka < 1 ? 1 : angka;
            updateNode('halaqah/' + kunciHalaqah(nama), { nomor: dataInfoHalaqah[nama].nomor }).catch(pesanGagalSimpan);
            renderDaftarHalaqahAdmin();
            window.mutqinToast('✅ Nomor kelompok diperbarui.');
        }

        function adminUbahRuangHalaqah(namaEncoded, nilai) {
            const nama = decodeURIComponent(namaEncoded);
            if (!dataInfoHalaqah[nama]) dataInfoHalaqah[nama] = {};
            dataInfoHalaqah[nama].ruang = String(nilai || '').trim();
            updateNode('halaqah/' + kunciHalaqah(nama), { ruang: dataInfoHalaqah[nama].ruang }).catch(pesanGagalSimpan);
            renderDaftarHalaqahAdmin();
            window.mutqinToast('✅ Ruang kelompok diperbarui.');
        }

        function adminTambahHalaqah() {
            const val = document.getElementById('adminInputHalaqah').value.trim();
            const ruang = document.getElementById('adminInputRuangHalaqah').value.trim();
            if (val && !dataHalaqah.includes(val)) {
                dataHalaqah.push(val);
                dataInfoHalaqah[val] = { nomor: dataHalaqah.length, ruang: ruang };
                simpanHalaqahBaru(val, dataHalaqah.length, ruang);
                document.getElementById('adminInputHalaqah').value = '';
                document.getElementById('adminInputRuangHalaqah').value = '';
            } else if (val) {
                alert('Nama kelompok halaqah tersebut sudah ada.');
            }
        }

        function adminHapusHalaqah(namaEncoded) {
            const nama = decodeURIComponent(namaEncoded);
            if (confirm(`Hapus ${nama}?`)) {
                dataHalaqah = dataHalaqah.filter(h => h !== nama);
                delete dataInfoHalaqah[nama];
                removeNode('halaqah/' + kunciHalaqah(nama)).catch(pesanGagalSimpan);
            }
        }

        // ---- KELOMPOK HALAQAH: CARI NAMA & EDIT (NAMA / NOMOR / RUANG) ----
        function bukaModalEditHalaqah(namaEncoded) {
            const nama = decodeURIComponent(namaEncoded);
            const idx = dataHalaqah.indexOf(nama);
            if (idx === -1) return;
            const info = infoHalaqah(nama, idx);

            document.getElementById('editHalaqahNamaLama').value = encodeURIComponent(nama);
            document.getElementById('editHalaqahNama').value = nama;
            document.getElementById('editHalaqahNomor').value = info.nomor;
            document.getElementById('editHalaqahRuang').value = info.ruang;

            document.getElementById('modalEditHalaqah').classList.remove('hidden');
        }

        function tutupModalEditHalaqah() {
            document.getElementById('modalEditHalaqah').classList.add('hidden');
        }

        document.getElementById('formEditHalaqah').onsubmit = function(e) {
            e.preventDefault();
            const namaLama = decodeURIComponent(document.getElementById('editHalaqahNamaLama').value);
            const namaBaru = document.getElementById('editHalaqahNama').value.trim();
            const nomorBaru = parseInt(document.getElementById('editHalaqahNomor').value, 10);
            const ruangBaru = document.getElementById('editHalaqahRuang').value.trim();

            if (!namaBaru) return alert('Nama kelompok halaqah tidak boleh kosong.');
            if (namaBaru !== namaLama && dataHalaqah.includes(namaBaru)) return alert('Nama kelompok halaqah tersebut sudah ada.');

            const idx = dataHalaqah.indexOf(namaLama);
            if (idx === -1) return;

            // Ganti nama kelompok di posisi yang sama, lalu perbarui info nomor & ruang
            dataHalaqah[idx] = namaBaru;
            delete dataInfoHalaqah[namaLama];
            dataInfoHalaqah[namaBaru] = {
                nomor: isNaN(nomorBaru) || nomorBaru < 1 ? 1 : nomorBaru,
                ruang: ruangBaru
            };

            // Sinkronkan seluruh data yang mengacu ke nama kelompok lama
            dataSantri.forEach(s => { if (s.halaqah === namaLama) s.halaqah = namaBaru; });
            dataGuru.forEach(g => { if (g.halaqah === namaLama) g.halaqah = namaBaru; });
            dataSetoran.forEach(st => { if (st.halaqah === namaLama) st.halaqah = namaBaru; });
            dataTasmi.forEach(t => { if (t.halaqah === namaLama) t.halaqah = namaBaru; });
            dataUjian.forEach(lembar => (lembar.baris || []).forEach(b => { if (b.halaqah === namaLama) b.halaqah = namaBaru; }));

            simpanRenameHalaqah(namaLama, namaBaru);
            tutupModalEditHalaqah();
            alert('✅ Data kelompok halaqah berhasil diperbarui!');
        };

        document.getElementById('formAdminTambahGuru').onsubmit = function(e) {
            e.preventDefault();
            if (!document.getElementById('adminHalaqahGuru').value) return alert('Buat Kelompok Halaqah terlebih dahulu di tab "Kelompok Halaqah".');
            simpanGuruBaru({
                id: 'g_' + Date.now(),
                nama: document.getElementById('adminNamaGuru').value.trim(),
                halaqah: document.getElementById('adminHalaqahGuru').value
            }, document.getElementById('adminPinGuru').value.trim());
            this.reset();
            alert('Akun Guru Pembimbing berhasil dibuat!');
        };

        function adminHapusGuru(id) {
            if (confirm('Hapus akun guru ini?')) {
                hapusGuruDb([id]);
            }
        }

        // ---- AKUN GURU: CARI NAMA & EDIT AKUN (NAMA / HALAQAH / PIN) ----
        function renderDaftarGuruAdmin() {
            const wadah = document.getElementById('adminListGuru');
            if (!wadah) return;
            const kata = (document.getElementById('adminCariGuru')?.value || '').trim().toLowerCase();
            const daftar = dataGuru.filter(g => !kata || (g.nama || '').toLowerCase().includes(kata) || (g.halaqah || '').toLowerCase().includes(kata));

            wadah.innerHTML = daftar.length
                ? daftar.map(g => `
                    <div class="p-3.5 border border-slate-200 rounded-xl bg-slate-50 flex justify-between items-center text-xs">
                        <div class="min-w-0">
                            <strong class="text-slate-800 text-sm block">${escapeHtmlMutqin(g.nama)}</strong>
                            <span class="text-emerald-700 font-semibold">${escapeHtmlMutqin(g.halaqah)}</span> |
                            <span class="text-slate-500">Password: <code class="bg-white px-1.5 py-0.5 rounded border font-bold">••••••</code> <span class="text-[10px] text-slate-400">ter-hash</span></span>
                        </div>
                        <div class="flex items-center gap-3 flex-shrink-0">
                            <button onclick="bukaModalEditGuru('${g.id}')" class="text-blue-600 font-bold hover:underline">Edit</button>
                            <button onclick="adminHapusGuru('${g.id}')" class="text-red-500 font-bold hover:underline">Hapus</button>
                        </div>
                    </div>
                `).join('')
                : `<p class="text-xs text-slate-400 italic col-span-full">${dataGuru.length ? 'Nama guru yang dicari tidak ditemukan.' : 'Belum ada akun guru terdaftar.'}</p>`;
        }

        function bukaModalEditGuru(id) {
            const g = dataGuru.find(item => item.id === id);
            if (!g) return;
            document.getElementById('editGuruId').value = g.id;
            document.getElementById('editGuruNama').value = g.nama;
            document.getElementById('editGuruPin').value = '';

            const selHalaqah = document.getElementById('editGuruHalaqah');
            const semuaHalaqah = Array.from(new Set([...dataHalaqah, g.halaqah]));
            selHalaqah.innerHTML = semuaHalaqah.map(h => `<option value="${escapeHtmlMutqin(h)}">${escapeHtmlMutqin(h)}</option>`).join('');
            selHalaqah.value = g.halaqah;

            document.getElementById('modalEditGuru').classList.remove('hidden');
        }

        function tutupModalEditGuru() {
            document.getElementById('modalEditGuru').classList.add('hidden');
        }

        document.getElementById('formEditGuru').onsubmit = function(e) {
            e.preventDefault();
            const id = document.getElementById('editGuruId').value;
            const namaBaru = document.getElementById('editGuruNama').value.trim();
            const halaqahBaru = document.getElementById('editGuruHalaqah').value;
            const pinBaru = document.getElementById('editGuruPin').value.trim();

            const idx = dataGuru.findIndex(item => item.id === id);
            if (idx === -1) return;
            const namaLama = dataGuru[idx].nama;
            dataGuru[idx].nama = namaBaru;
            dataGuru[idx].halaqah = halaqahBaru;

            // Sinkronkan nama guru pada riwayat setoran yang mengacu ke akun ini
            dataSetoran.forEach(st => {
                if (st.guruNama === namaLama) st.guruNama = namaBaru;
            });

            simpanGuruEdit(id, namaBaru, halaqahBaru, pinBaru, namaLama);
            tutupModalEditGuru();
            alert('✅ Data akun guru berhasil diperbarui!');
        };

        document.getElementById('formAdminTambahSantri').onsubmit = function(e) {
            e.preventDefault();
            if (!document.getElementById('adminHalaqahSantri').value) return alert('Buat Kelompok Halaqah terlebih dahulu di tab "Kelompok Halaqah".');
            simpanSantriBaru({
                id: 's_' + Date.now(),
                nama: document.getElementById('adminNamaSantri').value.trim(),
                halaqah: document.getElementById('adminHalaqahSantri').value,
                syahadah: normalisasiSyahadah(document.getElementById('adminSyahadahSantri').value)
            }, document.getElementById('adminPinSantri').value.trim());
            this.reset();
            isiDropdownSyahadahStatis();
            alert('Data Siswa berhasil ditambahkan!');
        };

        document.getElementById('formGantiPasswordAdmin').onsubmit = async function(e) {
            e.preventDefault();
            const baru = document.getElementById('inputPasswordBaruAdmin').value.trim();
            const lama = prompt('Konfirmasi: masukkan password Administrator saat ini:');
            if (lama === null) return;
            try {
                await authMod.masukDenganBukti('admin', 'admin', lama); // verifikasi password lama lewat rules
            } catch (err) {
                return alert('Password saat ini salah!');
            }
            try {
                const hash = await authMod.hashPin(baru);
                await setNode('akunAdmin', { hash: hash });
                updateNode('system/status', { terinisialisasi: true, versi: 3, waktu: Date.now() }).catch(() => {});
                this.reset();
                alert('✅ Password Administrator berhasil diperbarui!');
            } catch (err) {
                alert('Gagal menyimpan password baru: ' + (err && err.message ? err.message : err));
            }
        };

        // =========================================================================
        // 8B. DOWNLOAD TEMPLATE & UPLOAD EXCEL (SISWA & GURU)
        // =========================================================================
        async function downloadTemplateSiswaGuru() {
            await pastikanXlsx();
            const ws = XLSX.utils.json_to_sheet([
                { "Nama_Siswa": "Ahmad Zaki", "PIN_Akses": "12345", "Syahadah": "Syahadah 1" },
                { "Nama_Siswa": "Fatimah Az-Zahra", "PIN_Akses": "54321", "Syahadah": "Syahadah 2" }
            ]);
            const wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, ws, "Template_Siswa");
            XLSX.writeFile(wb, "Template_Siswa_Halaqah_MUTQIN.xlsx");
        }

        function prosesUploadSiswaGuru() {
            if (!currentUser || currentUser.role !== 'guru') return;
            const antreanImpor = [];
            const fileInput = document.getElementById('fileSiswaGuruInput');
            if (!fileInput.files.length) return alert('Pilih file Excel terlebih dahulu!');
            const guru = currentUser.data;
            const reader = new FileReader();
            reader.onload = async function(e) {
                await pastikanXlsx();
                const wb = XLSX.read(new Uint8Array(e.target.result), { type: 'array' });
                const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]]);
                let count = 0;
                rows.forEach(row => {
                    const nama = String(row.Nama_Siswa || row['Nama Siswa'] || '').trim();
                    const pin = String(row.PIN_Akses || row['PIN Akses'] || '12345').trim();
                    const syahadah = normalisasiSyahadah(row.Syahadah || row['Tingkatan'] || '');
                    if (nama) {
                        antreanImpor.push({ nama: nama, halaqah: guru.halaqah, syahadah: syahadah, pin: pin });
                        count++;
                    }
                });
                if (count > 0) {
                    await imporseSantriBanyak(antreanImpor);
                    fileInput.value = '';
                    alert(`✅ Berhasil mengimpor ${count} data siswa ke ${guru.halaqah}!`);
                } else {
                    alert('⚠️ Tidak ada data valid yang ditemukan. Pastikan kolom sesuai template (Nama_Siswa, PIN_Akses).');
                }
            };
            reader.readAsArrayBuffer(fileInput.files[0]);
        }

        async function downloadTemplateGuruAdmin() {
            await pastikanXlsx();
            const contohHalaqah = dataHalaqah[0] || "Halaqah Abu Bakar";
            const ws = XLSX.utils.json_to_sheet([
                { "Nama_Guru": "Ustadz Ahmad", "Halaqah": contohHalaqah, "Password_PIN": "guru123" },
                { "Nama_Guru": "Ustadzah Aisyah", "Halaqah": contohHalaqah, "Password_PIN": "guru456" }
            ]);
            const wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, ws, "Template_Guru");
            XLSX.writeFile(wb, "Template_Guru_MUTQIN.xlsx");
        }

        function prosesUploadGuruAdmin() {
            const antreanImpor = [];
            const fileInput = document.getElementById('fileGuruAdminInput');
            if (!fileInput.files.length) return alert('Pilih file Excel terlebih dahulu!');
            const reader = new FileReader();
            reader.onload = async function(e) {
                await pastikanXlsx();
                const wb = XLSX.read(new Uint8Array(e.target.result), { type: 'array' });
                const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]]);
                let count = 0;
                rows.forEach(row => {
                    const nama = String(row.Nama_Guru || row['Nama Guru'] || '').trim();
                    const halaqah = String(row.Halaqah || dataHalaqah[0] || 'Halaqah Umum').trim();
                    const pin = String(row.Password_PIN || row['Password PIN'] || '123456').trim();
                    if (nama) {
                        antreanImpor.push({ nama: nama, halaqah: halaqah, pin: pin });
                        count++;
                    }
                });
                if (count > 0) {
                    await imporseGuruBanyak(antreanImpor);
                    fileInput.value = '';
                    alert(`✅ Berhasil mengimpor ${count} akun guru pembimbing!`);
                } else {
                    alert('⚠️ Tidak ada data valid yang ditemukan. Pastikan kolom sesuai template (Nama_Guru, Halaqah, Password_PIN).');
                }
            };
            reader.readAsArrayBuffer(fileInput.files[0]);
        }

        async function downloadTemplateSiswaAdmin() {
            await pastikanXlsx();
            const contohHalaqah = dataHalaqah[0] || "Halaqah Abu Bakar";
            const ws = XLSX.utils.json_to_sheet([
                { "Nama_Siswa": "Muhammad Fatih", "Halaqah": contohHalaqah, "PIN_Akses": "12345", "Syahadah": "Syahadah 1" },
                { "Nama_Siswa": "Zainab Al-Kubra", "Halaqah": contohHalaqah, "PIN_Akses": "67890", "Syahadah": "Syahadah 3" }
            ]);
            const wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, ws, "Template_Siswa");
            XLSX.writeFile(wb, "Template_Siswa_MUTQIN.xlsx");
        }

        function prosesUploadSiswaAdmin() {
            const antreanImpor = [];
            const fileInput = document.getElementById('fileSiswaAdminInput');
            if (!fileInput.files.length) return alert('Pilih file Excel terlebih dahulu!');
            const reader = new FileReader();
            reader.onload = async function(e) {
                await pastikanXlsx();
                const wb = XLSX.read(new Uint8Array(e.target.result), { type: 'array' });
                const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]]);
                let count = 0;
                rows.forEach(row => {
                    const nama = String(row.Nama_Siswa || row['Nama Siswa'] || '').trim();
                    const halaqah = String(row.Halaqah || dataHalaqah[0] || 'Halaqah Umum').trim();
                    const pin = String(row.PIN_Akses || row['PIN Akses'] || '12345').trim();
                    const syahadah = normalisasiSyahadah(row.Syahadah || row['Tingkatan'] || '');
                    if (nama) {
                        if (!dataHalaqah.includes(halaqah)) dataHalaqah.push(halaqah);
                        antreanImpor.push({ nama: nama, halaqah: halaqah, syahadah: syahadah, pin: pin });
                        count++;
                    }
                });
                if (count > 0) {
                    await imporseSantriBanyak(antreanImpor);
                    // Halaqah baru dari file Excel ikut didaftarkan (khusus Administrator)
                    const halaqahBaru = {};
                    antreanImpor.forEach(s => { if (s.halaqah && !dataHalaqah.includes(s.halaqah)) halaqahBaru[s.halaqah] = true; });
                    for (const nama of Object.keys(halaqahBaru)) {
                        dataHalaqah.push(nama);
                        dataInfoHalaqah[nama] = { nomor: dataHalaqah.length, ruang: '' };
                        await setNode('halaqah/' + kunciHalaqah(nama), { nomor: dataHalaqah.length, ruang: '' }).catch(pesanGagalSimpan);
                    }
                    fileInput.value = '';
                    alert(`✅ Berhasil mengimpor ${count} data siswa!`);
                } else {
                    alert('⚠️ Tidak ada data valid yang ditemukan. Pastikan kolom sesuai template (Nama_Siswa, Halaqah, PIN_Akses).');
                }
            };
            reader.readAsArrayBuffer(fileInput.files[0]);
        }

        // =========================================================================
        // 8C. EDIT DATA SISWA & TABEL PEMBAGIAN KELOMPOK TAHFIDZ (REAL-TIME)
        // =========================================================================
        function bukaModalEditSiswa(id) {
            const s = dataSantri.find(item => item.id === id);
            if (!s) return;
            document.getElementById('editSiswaId').value = s.id;
            document.getElementById('editSiswaNama').value = s.nama;
            document.getElementById('editSiswaPin').value = '';

            const selHalaqah = document.getElementById('editSiswaHalaqah');
            const semuaHalaqah = Array.from(new Set([...dataHalaqah, s.halaqah]));
            selHalaqah.innerHTML = semuaHalaqah.map(h => `<option value="${escapeHtmlMutqin(h)}">${escapeHtmlMutqin(h)}</option>`).join('');
            selHalaqah.value = s.halaqah;

            const selSyahadah = document.getElementById('editSiswaSyahadah');
            selSyahadah.innerHTML = opsiSyahadahHtml(syahadahSiswa(s));

            document.getElementById('modalEditSiswa').classList.remove('hidden');
        }

        function tutupModalEditSiswa() {
            document.getElementById('modalEditSiswa').classList.add('hidden');
        }

        document.getElementById('formEditSiswa').onsubmit = function(e) {
            e.preventDefault();
            const id = document.getElementById('editSiswaId').value;
            const namaBaru = document.getElementById('editSiswaNama').value.trim();
            const halaqahBaru = document.getElementById('editSiswaHalaqah').value;
            const pinBaru = document.getElementById('editSiswaPin').value.trim();
            const syahadahBaru = normalisasiSyahadah(document.getElementById('editSiswaSyahadah').value);

            const idx = dataSantri.findIndex(item => item.id === id);
            if (idx !== -1) {
                dataSantri[idx].nama = namaBaru;
                dataSantri[idx].halaqah = halaqahBaru;
                dataSantri[idx].syahadah = syahadahBaru;

                dataSetoran.forEach(st => {
                    if (st.santriId === id) {
                        st.santriNama = namaBaru;
                        st.halaqah = halaqahBaru;
                    }
                });
                dataTasmi.forEach(t => {
                    if (t.santriId === id) {
                        t.santriNama = namaBaru;
                        t.halaqah = halaqahBaru;
                        t.syahadah = syahadahBaru;
                    }
                });

                simpanSantriEdit(id, namaBaru, halaqahBaru, syahadahBaru, pinBaru);
                tutupModalEditSiswa();
                alert('✅ Data siswa berhasil diperbarui!');
            }
        };

        // ---- INFO / RINCIAN RIWAYAT SISWA (UJIAN KENAIKAN, TASMI', SETORAN) ----
        function bukaModalInfoSiswa(id) {
            const s = dataSantri.find(item => item.id === id);
            if (!s) return;
            const guruObj = dataGuru.filter(g => g.halaqah === s.halaqah).map(g => g.nama).join(', ') || 'Belum ditentukan';
            const setoranSiswa = dataSetoran.filter(st => st.santriId === id);
            const tasmiSiswa = dataTasmi.filter(t => t.santriId === id);
            const ujianSiswa = [];
            dataUjian.forEach(lembar => {
                (lembar.baris || []).forEach(b => { if (b.santriId === id) ujianSiswa.push({ lembar: lembar, baris: b }); });
            });
            const rataSetoran = setoranSiswa.length
                ? (setoranSiswa.reduce((a, b) => a + Number(b.nilai || 0), 0) / setoranSiswa.length).toFixed(1)
                : null;

            document.getElementById('infoSiswaSub').innerHTML = `${escapeHtmlMutqin(s.nama)} • ${escapeHtmlMutqin(s.halaqah)} • Pembimbing: ${escapeHtmlMutqin(guruObj)}`;

            const htmlUjian = ujianSiswa.length
                ? ujianSiswa.map(item => {
                    const b = item.baris;
                    const rata = hitungRataUjianSiswa(b.daftarSurat);
                    const suratHtml = (b.daftarSurat || []).filter(x => x.surat || (x.nilai !== '' && x.nilai !== undefined)).map(x => {
                        const p = (x.nilai !== '' && x.nilai !== undefined && !isNaN(Number(x.nilai))) ? dapatkanPredikat(x.nilai) : null;
                        return `<tr class="border-b border-slate-100">
                                    <td class="py-1.5 pr-2 font-semibold text-slate-700">${escapeHtmlMutqin(bersihNomorSurah(x.surat) || '-')}</td>
                                    <td class="py-1.5 pr-2 text-center font-bold">${escapeHtmlMutqin(x.nilai === '' || x.nilai === undefined ? '-' : x.nilai)}</td>
                                    <td class="py-1.5">${p ? `<span class="inline-flex items-center gap-1 px-1.5 py-0.5 rounded border text-[10px] font-bold ${p.badge}"><span class="font-arab text-xs">${p.arab}</span><span>${p.latin}</span></span>` : '-'}</td>
                                </tr>`;
                    }).join('');
                    return `
                        <div class="border border-slate-200 rounded-xl p-3 bg-white space-y-2">
                            <div class="flex flex-wrap items-center gap-2 text-[11px]">
                                <span class="font-bold text-slate-700">📅 ${escapeHtmlMutqin(item.lembar.tempatTanggal || item.lembar.tanggalSimpan || '-')}</span>
                                <span class="text-slate-500">Level: <strong>${escapeHtmlMutqin(item.lembar.level || '-')}</strong></span>
                                ${badgeSyahadahHtml(b.syahadahAwal)}<span class="text-slate-400">→</span>${badgeSyahadahHtml(b.syahadahBaru || b.syahadahAwal)}
                                <span class="px-2 py-0.5 rounded-full text-[10px] font-bold ${b.status === 'Naik' ? 'bg-emerald-600 text-white' : b.status === 'Menetap' ? 'bg-amber-500 text-white' : 'bg-slate-300 text-slate-700'}">${escapeHtmlMutqin(b.status || 'Belum ditentukan')}</span>
                            </div>
                            <p class="text-[11px] text-slate-500">Pengampu: <strong>${escapeHtmlMutqin(item.lembar.pengampu || '-')}</strong> • Penguji: <strong>${escapeHtmlMutqin(item.lembar.penguji || '-')}</strong>${item.lembar.tampilRata && rata !== null ? ` • Rata-rata: <strong>${rata}</strong>` : ''}</p>
                            <table class="w-full text-[11px] text-left">
                                <thead><tr class="text-slate-500 border-b border-slate-200"><th class="py-1">Surat</th><th class="py-1 text-center w-16">Nilai</th><th class="py-1 w-40">Predikat</th></tr></thead>
                                <tbody>${suratHtml || `<tr><td colspan="3" class="py-2 text-slate-400 italic">Belum ada nilai surat.</td></tr>`}</tbody>
                            </table>
                        </div>
                    `;
                }).join('')
                : `<p class="text-xs text-slate-400 italic">Belum ada riwayat ujian kenaikan tersimpan.</p>`;

            const htmlTasmi = tasmiSiswa.length
                ? tasmiSiswa.map(t => {
                    const nilaiAkhir = hitungNilaiTasmi(t);
                    const p = nilaiAkhir !== null ? dapatkanPredikat(nilaiAkhir) : null;
                    const aspekHtml = ASPEK_TASMI.map(a => {
                        const v = (t.nilaiAspek || {})[a.key];
                        return `<span class="text-[10px] bg-slate-50 border border-slate-200 rounded-lg px-2 py-0.5">${a.label}: <strong>${v === '' || v === undefined ? '-' : escapeHtmlMutqin(v)}</strong></span>`;
                    }).join('');
                    return `
                        <div class="border border-emerald-200 rounded-xl p-3 bg-emerald-50/40 space-y-1.5">
                            <div class="flex flex-wrap items-center gap-2 text-[11px]">
                                <span class="font-bold text-emerald-800">🎙️ ${escapeHtmlMutqin(t.juz || '-')}</span>
                                <span class="text-slate-500">📅 ${escapeHtmlMutqin(t.tanggalUji || t.tanggalDaftar || '-')}</span>
                                <span class="px-2 py-0.5 rounded-full text-[10px] font-bold ${t.status === 'Selesai' ? 'bg-emerald-600 text-white' : t.status === 'Diuji' ? 'bg-blue-600 text-white' : 'bg-amber-500 text-white'}">${escapeHtmlMutqin(t.status)}</span>
                                <span class="text-slate-500">Penguji: <strong>${escapeHtmlMutqin(t.penguji || '-')}</strong></span>
                            </div>
                            <div class="flex flex-wrap gap-1.5">${aspekHtml}</div>
                            ${p ? `<div class="text-xs">Nilai Akhir: <strong>${nilaiAkhir}</strong> — <span class="font-arab text-sm">${p.arab}</span> (${p.latin})</div><p class="text-[11px] text-slate-600">${p.keterangan}</p>` : `<p class="text-[11px] text-slate-500 italic">Belum dinilai.</p>`}
                            ${t.catatan ? `<p class="text-[11px] text-slate-600">Catatan: ${escapeHtmlMutqin(t.catatan)}</p>` : ''}
                        </div>
                    `;
                }).join('')
                : `<p class="text-xs text-slate-400 italic">Belum pernah mengikuti tasmi'.</p>`;

            const htmlSetoran = setoranSiswa.length
                ? `<div class="overflow-x-auto"><table class="w-full text-[11px] text-left border-collapse">
                        <thead><tr class="bg-slate-100 text-slate-600"><th class="p-2">Tanggal</th><th class="p-2">Jenis</th><th class="p-2">Surah &amp; Ayat</th><th class="p-2 text-center">Nilai</th><th class="p-2">Predikat</th><th class="p-2 text-center">Ortu</th></tr></thead>
                        <tbody>${setoranSiswa.slice(0, 40).map(st => {
                            const p = dapatkanPredikat(st.nilai);
                            return `<tr class="border-b border-slate-100">
                                <td class="p-2 whitespace-nowrap text-slate-500">${escapeHtmlMutqin(st.tanggal)}</td>
                                <td class="p-2">${escapeHtmlMutqin(st.jenis)}</td>
                                <td class="p-2 font-semibold">${escapeHtmlMutqin(bersihNomorSurah(st.surah))} : ${escapeHtmlMutqin(st.ayatDari)}-${escapeHtmlMutqin(st.ayatSampai)}</td>
                                <td class="p-2 text-center font-bold">${escapeHtmlMutqin(st.nilai)}</td>
                                <td class="p-2"><span class="inline-flex items-center gap-1 px-1.5 py-0.5 rounded border text-[10px] font-bold ${p.badge}"><span class="font-arab text-xs">${p.arab}</span><span>${p.latin}</span></span></td>
                                <td class="p-2 text-center">${st.validasi_ortu ? '✅' : '⏳'}</td>
                            </tr>`;
                        }).join('')}</tbody>
                    </table></div>${setoranSiswa.length > 40 ? `<p class="text-[11px] text-slate-400 italic mt-1">Menampilkan 40 setoran terbaru dari ${setoranSiswa.length} setoran.</p>` : ''}`
                : `<p class="text-xs text-slate-400 italic">Belum ada setoran harian.</p>`;

            document.getElementById('isiInfoSiswa').innerHTML = `
                <div class="grid grid-cols-2 sm:grid-cols-4 gap-2.5">
                    <div class="bg-emerald-50 border border-emerald-200 rounded-xl p-3 text-center">
                        <span class="block text-[10px] font-bold uppercase text-emerald-700">Syahadah</span>
                        <span class="block text-sm font-black text-emerald-800 mt-0.5">${escapeHtmlMutqin(syahadahSiswa(s))}</span>
                    </div>
                    <div class="bg-blue-50 border border-blue-200 rounded-xl p-3 text-center">
                        <span class="block text-[10px] font-bold uppercase text-blue-700">Setoran</span>
                        <span class="block text-sm font-black text-blue-800 mt-0.5">${setoranSiswa.length}</span>
                    </div>
                    <div class="bg-amber-50 border border-amber-200 rounded-xl p-3 text-center">
                        <span class="block text-[10px] font-bold uppercase text-amber-700">Ujian</span>
                        <span class="block text-sm font-black text-amber-800 mt-0.5">${ujianSiswa.length}</span>
                    </div>
                    <div class="bg-purple-50 border border-purple-200 rounded-xl p-3 text-center">
                        <span class="block text-[10px] font-bold uppercase text-purple-700">Tasmi'</span>
                        <span class="block text-sm font-black text-purple-800 mt-0.5">${tasmiSiswa.length}</span>
                    </div>
                </div>
                ${rataSetoran !== null ? `<p class="text-[11px] text-slate-500">Rata-rata nilai setoran harian: <strong class="text-slate-700">${rataSetoran}</strong> • PIN Akses: <code class="bg-slate-100 px-1.5 py-0.5 rounded font-bold text-emerald-700">•••••</code> (ter-hash)</p>` : ''}
                <div class="space-y-2">
                    <h4 class="text-xs font-bold uppercase text-slate-600 border-b pb-1.5">📜 Rincian Riwayat Ujian Kenaikan</h4>
                    ${htmlUjian}
                </div>
                <div class="space-y-2">
                    <h4 class="text-xs font-bold uppercase text-slate-600 border-b pb-1.5">🎙️ Rincian Riwayat Tasmi'</h4>
                    ${htmlTasmi}
                </div>
                <div class="space-y-2">
                    <h4 class="text-xs font-bold uppercase text-slate-600 border-b pb-1.5">📖 Riwayat Setoran Harian</h4>
                    ${htmlSetoran}
                </div>
            `;
            document.getElementById('modalInfoSiswa').classList.remove('hidden');
        }

        function tutupModalInfoSiswa() {
            document.getElementById('modalInfoSiswa').classList.add('hidden');
        }

        function pseudoAcak(seed) {
            let state = seed % 2147483647;
            if (state <= 0) state += 2147483646;
            return function () {
                state = state * 16807 % 2147483647;
                return (state - 1) / 2147483646;
            };
        }

        function dapatkanDataKelompokLengkap() {
            const mode = pengaturanKelompok.mode || 'halaqah';

            if (mode === 'syahadah') {
                return DAFTAR_SYAHADAH.map((tingkat, idx) => {
                    const siswaList = dataSantri
                        .filter(s => syahadahSiswa(s) === tingkat)
                        .slice()
                        .sort((a, b) => (a.nama || '').localeCompare(b.nama || '', 'id'));
                    const guruList = Array.from(new Set(siswaList.map(s => dataGuru.filter(g => g.halaqah === s.halaqah).map(g => g.nama).join(', ')).filter(Boolean)));
                    const ruangList = Array.from(new Set(siswaList.map(s => infoHalaqah(s.halaqah, 0).ruang).filter(Boolean)));
                    return {
                        nomor: idx + 1,
                        ruang: ruangList.join(', '),
                        halaqahAsli: tingkat,
                        halaqahBersih: tingkat,
                        guruText: guruList.length ? guruList.join(', ') : 'Belum ditentukan',
                        siswaList: siswaList,
                        infoTingkatan: true
                    };
                }).filter(k => k.siswaList.length > 0);
            }

            if (mode === 'gabungan') {
                const jumlah = Math.min(12, Math.max(1, Number(pengaturanKelompok.jumlahGabungan) || 3));
                const urutSyahadah = dataSantri.slice().sort((a, b) =>
                    DAFTAR_SYAHADAH.indexOf(syahadahSiswa(a)) - DAFTAR_SYAHADAH.indexOf(syahadahSiswa(b)) ||
                    (a.nama || '').localeCompare(b.nama || '', 'id')
                );
                let daftarSiswa = urutSyahadah;
                if ((pengaturanKelompok.metodeGabungan || 'acak') === 'acak') {
                    const rand = pseudoAcak(Number(pengaturanKelompok.seedGabungan) || 1);
                    daftarSiswa = urutSyahadah.slice();
                    for (let i = daftarSiswa.length - 1; i > 0; i--) {
                        const j = Math.floor(rand() * (i + 1));
                        const tmp = daftarSiswa[i];
                        daftarSiswa[i] = daftarSiswa[j];
                        daftarSiswa[j] = tmp;
                    }
                }
                const wadah = Array.from({ length: jumlah }, () => []);
                daftarSiswa.forEach((s, i) => wadah[i % jumlah].push(s));
                return wadah.map((siswaList, idx) => {
                    const tingkatUnik = Array.from(new Set(siswaList.map(s => syahadahSiswa(s))));
                    const guruList = Array.from(new Set(siswaList.map(s => dataGuru.filter(g => g.halaqah === s.halaqah).map(g => g.nama).join(', ')).filter(Boolean)));
                    return {
                        nomor: idx + 1,
                        ruang: '',
                        halaqahAsli: 'Kelompok Gabungan ' + (idx + 1),
                        halaqahBersih: 'Kelompok Gabungan ' + (idx + 1),
                        guruText: guruList.length ? guruList.join(', ') : 'Belum ditentukan',
                        siswaList: siswaList,
                        infoTingkatan: true,
                        ringkasTingkatan: tingkatUnik.join(', ')
                    };
                });
            }

            const halaqahMurni = dataHalaqah.filter(h => !h.toUpperCase().includes('(') || h.trim() === 'SYAHADAH 3');
            const semuaHalaqah = Array.from(new Set([
                ...halaqahMurni,
                ...dataGuru.map(g => g.halaqah),
                ...dataSantri.map(s => s.halaqah)
            ]));

            const daftar = semuaHalaqah.map((h, idx) => {
                const hBersih = h.split('(')[0].trim();
                const guruList = dataGuru.filter(g => g.halaqah === h || g.halaqah.toLowerCase() === hBersih.toLowerCase()).map(g => g.nama);
                const guruText = guruList.length ? guruList.join(', ') : 'Belum ditentukan';
                const siswaDiHalaqah = dataSantri.filter(s => s.halaqah === h || s.halaqah.toLowerCase() === hBersih.toLowerCase());
                const info = infoHalaqah(h, idx);
                return {
                    nomor: info.nomor,
                    ruang: info.ruang,
                    halaqahAsli: h,
                    halaqahBersih: hBersih,
                    guruText: guruText,
                    siswaList: siswaDiHalaqah,
                    infoTingkatan: true
                };
            });

            return daftar.sort((a, b) => a.nomor - b.nomor || a.halaqahBersih.localeCompare(b.halaqahBersih, 'id'));
        }

        function labelModeKelompok() {
            const mode = pengaturanKelompok.mode || 'halaqah';
            if (mode === 'syahadah') return 'Mode: Per Tingkatan Syahadah';
            if (mode === 'gabungan') return 'Mode: Gabungan Beda Syahadah (' + (pengaturanKelompok.jumlahGabungan || 3) + ' kelompok)';
            return 'Mode: Halaqah';
        }

        function renderTabelPembagianKelompok(containerId, keyword = '') {
            const container = document.getElementById(containerId);
            if (!container) return;
            const q = keyword.trim().toLowerCase();

            const daftarKelompok = dapatkanDataKelompokLengkap();

            const cardsHtml = daftarKelompok.map(kel => {
                const matchHeader = kel.halaqahAsli.toLowerCase().includes(q) || kel.guruText.toLowerCase().includes(q) || (kel.ruang || '').toLowerCase().includes(q);
                const siswaTampil = matchHeader
                    ? kel.siswaList
                    : kel.siswaList.filter(s => s.nama.toLowerCase().includes(q) || syahadahSiswa(s).toLowerCase().includes(q));

                if (q && !matchHeader && siswaTampil.length === 0) return '';

                return `
                    <div class="border border-slate-300 rounded-xl overflow-hidden bg-white shadow-sm flex flex-col relative group kartu-masuk">
                        <div class="bg-slate-200 px-3 py-2 text-center border-b border-slate-300 relative">
                            <div class="font-black text-slate-800 text-xs uppercase tracking-wide">${escapeHtmlMutqin(kel.halaqahBersih)}</div>
                            <div class="text-[10px] text-slate-600 font-semibold">Kelompok ${kel.nomor} • ${kel.siswaList.length} Siswa</div>
                            ${kel.ringkasTingkatan ? `<div class="text-[9px] text-slate-500 mt-0.5">${escapeHtmlMutqin(kel.ringkasTingkatan)}</div>` : ''}
                        </div>
                        <div class="bg-emerald-50 px-3 py-2 border-b border-slate-300 text-[11px] space-y-0.5">
                            <div><span class="font-bold text-slate-600">GURU :</span> <strong class="text-emerald-800">${escapeHtmlMutqin(kel.guruText)}</strong></div>
                            <div><span class="font-bold text-slate-600">RUANG :</span> <strong class="text-slate-700">${escapeHtmlMutqin(kel.ruang || '-')}</strong></div>
                        </div>
                        <div class="overflow-x-auto flex-grow">
                            <table class="w-full text-left text-[11px] border-collapse">
                                <thead>
                                    <tr class="bg-slate-100 text-slate-600 border-b border-slate-300">
                                        <th class="py-1.5 px-2.5 border-r border-slate-200 w-9 text-center">No</th>
                                        <th class="py-1.5 px-2.5">Nama Siswa</th>
                                        <th class="py-1.5 px-2.5 w-24">Syahadah</th>
                                    </tr>
                                </thead>
                                <tbody class="divide-y divide-slate-200">
                                    ${siswaTampil.length
                                        ? siswaTampil.map((s, i) => `
                                            <tr class="hover:bg-slate-50">
                                                <td class="py-1.5 px-2.5 border-r border-slate-200 text-center text-slate-500 font-medium">${i + 1}</td>
                                                <td class="py-1.5 px-2.5 font-semibold text-slate-800">${escapeHtmlMutqin(s.nama)}</td>
                                                <td class="py-1.5 px-2.5">${badgeSyahadahHtml(syahadahSiswa(s))}</td>
                                            </tr>
                                        `).join('')
                                        : `<tr><td colspan="3" class="py-3 px-2.5 text-center text-slate-400 italic">Belum ada siswa di kelompok ini</td></tr>`
                                    }
                                </tbody>
                            </table>
                        </div>
                    </div>
                `;
            }).filter(Boolean).join('');

            container.innerHTML = cardsHtml || `<div class="col-span-full text-center text-xs text-slate-400 italic py-6">Tidak ditemukan kelompok, guru, atau siswa yang cocok.</div>`;
        }

        function exportPDFPembagianKelompok() {
            const daftarKelompok = dapatkanDataKelompokLengkap();
            if (!daftarKelompok.length) return alert('Belum ada data kelompok halaqah untuk dicetak.');

            document.getElementById('pdfKelompokTanggal').innerText = new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });
            document.getElementById('pdfKelompokMode').innerText = labelModeKelompok();

            // Setiap halaman landscape berisi 6 kartu: 3 di baris atas, 3 di baris bawah
            const kelompokPerHalaman = 6;
            // Kapasitas siswa per kartu agar tabel siswa TIDAK pernah terpotong di dalam kartu (tinggi kartu 82mm).
            // Jika siswa lebih dari kapasitas, sisa siswa otomatis mengalir ke kartu "Lanjutan" di halaman berikutnya.
            const siswaPerKartu = 16;

            const kartuDatar = [];
            daftarKelompok.forEach(kel => {
                const daftarSiswa = kel.siswaList || [];
                const totalBagian = Math.max(1, Math.ceil(daftarSiswa.length / siswaPerKartu));
                for (let bagian = 0; bagian < totalBagian; bagian++) {
                    kartuDatar.push({
                        kel: kel,
                        potongan: daftarSiswa.slice(bagian * siswaPerKartu, (bagian + 1) * siswaPerKartu),
                        bagian: bagian,
                        totalBagian: totalBagian,
                        mulaiDari: bagian * siswaPerKartu + 1,
                        totalSiswa: daftarSiswa.length
                    });
                }
            });

            const halamanList = [];
            for (let i = 0; i < kartuDatar.length; i += kelompokPerHalaman) {
                halamanList.push(kartuDatar.slice(i, i + kelompokPerHalaman));
            }

            const kartuKelompokPdf = (item, tinggiKotak) => {
                const kel = item.kel;
                const labelLanjutan = item.bagian > 0 ? ` (Lanjutan ${item.bagian + 1}/${item.totalBagian})` : '';
                const labelJumlah = item.totalBagian > 1
                    ? `Siswa ${item.mulaiDari}-${item.mulaiDari + item.potongan.length - 1} dari ${item.totalSiswa}`
                    : `${kel.siswaList.length} Siswa`;
                return `
                <div style="border: 1px solid #334155; border-radius: 5px; overflow: hidden; height: ${tinggiKotak}mm; box-sizing: border-box; display: flex; flex-direction: column;">
                    <div style="background-color: #e2e8f0; padding: 3px 6px; text-align: center; border-bottom: 1px solid #334155;">
                        <div style="font-weight: bold; font-size: 8pt; text-transform: uppercase; color: #0f172a; line-height: 1.15;">${escapeHtmlMutqin(kel.halaqahBersih)}${escapeHtmlMutqin(labelLanjutan)}</div>
                        <div style="font-size: 6.5pt; color: #475569;">Kelompok ${kel.nomor} • ${labelJumlah}</div>
                    </div>
                    <div style="background-color: #ecfdf5; padding: 2.5px 6px; border-bottom: 1px solid #334155; font-size: 6.8pt; line-height: 1.25;">
                        <div><strong>GURU :</strong> <span style="color: #065f46; font-weight: bold;">${escapeHtmlMutqin(kel.guruText)}</span></div>
                        <div><strong>RUANG :</strong> <span style="color: #334155; font-weight: bold;">${escapeHtmlMutqin(kel.ruang || '-')}</span></div>
                    </div>
                    <table style="width: 100%; border-collapse: collapse; font-size: 6.8pt; table-layout: fixed;">
                        <thead>
                            <tr style="background-color: #f1f5f9; border-bottom: 1px solid #cbd5e1;">
                                <th style="padding: 2px 4px; border-right: 1px solid #cbd5e1; width: 20px; text-align: center;">No</th>
                                <th style="padding: 2px 5px; text-align: left;">Nama Siswa</th>
                                <th style="padding: 2px 5px; text-align: left; width: 62px;">Syahadah</th>
                            </tr>
                        </thead>
                        <tbody>
                            ${item.potongan.length
                                ? item.potongan.map((s, i) => `
                                    <tr style="border-bottom: 1px solid #e2e8f0;">
                                        <td style="padding: 1.6px 4px; border-right: 1px solid #e2e8f0; text-align: center;">${item.mulaiDari + i}</td>
                                        <td style="padding: 1.6px 5px; font-weight: 600; overflow: hidden; white-space: nowrap; text-overflow: ellipsis;">${escapeHtmlMutqin(s.nama)}</td>
                                        <td style="padding: 1.6px 5px; color: #065f46;">${escapeHtmlMutqin(syahadahSiswa(s))}</td>
                                    </tr>
                                `).join('')
                                : `<tr><td colspan="3" style="padding: 5px; text-align: center; color: #64748b; font-style: italic;">Belum ada siswa</td></tr>`
                            }
                        </tbody>
                    </table>
                </div>
            `;
            };

            const contentHtml = halamanList.map((grupHalaman, pageIdx) => {
                const barisAtas = grupHalaman.slice(0, 3);
                const barisBawah = grupHalaman.slice(3, 6);
                const gridBaris = (daftarBaris) => `
                    <div style="display: grid; grid-template-columns: repeat(3, 1fr); gap: 6px; align-items: start;">
                        ${daftarBaris.map(item => kartuKelompokPdf(item, 82)).join('')}
                        ${Array.from({ length: Math.max(0, 3 - daftarBaris.length) }, () => '<div></div>').join('')}
                    </div>
                `;
                return `
                    <div style="${pageIdx < halamanList.length - 1 ? 'page-break-after: always;' : ''} padding-bottom: 2px;">
                        ${gridBaris(barisAtas)}
                        <div style="height: 6px;"></div>
                        ${barisBawah.length ? gridBaris(barisBawah) : ''}
                        <div style="text-align: right; font-size: 6.5pt; color: #64748b; margin-top: 4px;">Halaman ${pageIdx + 1} dari ${halamanList.length} • MUTQIN</div>
                    </div>
                `;
            }).join('');

            document.getElementById('pdfKelompokContent').innerHTML = contentHtml;

            const element = document.getElementById('pdfKelompokContainer');
            // Konten ASLI (font & padding sama dengan container PDF) dipakai untuk pratinjau, cetak, dan PDF
            const htmlAsli = '<div style="font-family: sans-serif; padding: 10px;">' + element.innerHTML + '</div>';
            // Versi pratinjau: batas halaman ditandai garis putus-putus (pemisah nyata tetap page-break-after)
            const htmlPratinjau = String(htmlAsli).split('page-break-after: always;').join('page-break-after: always; border-top: 2px dashed #64748b; margin-top: 18px;');
            bukaPratinjauSuratUmum({
                judul: 'Pratinjau Pembagian Kelompok Halaqah',
                html: htmlPratinjau,
                htmlCetak: htmlAsli,
                orientasi: 'lanskap',
                info: `Kertas A4 lanskap • ${halamanList.length} halaman • ${daftarKelompok.length} kelompok (${kartuDatar.length} kartu) • garis putus-putus = batas halaman.`,
                unduh: () => jalankanPdfPembagianKelompok()
            });
        }

        function jalankanPdfPembagianKelompok() {
            const element = document.getElementById('pdfKelompokContainer');
            element.style.display = 'block';
            element.style.width = LEBAR_KANVAS_LANSKAP + 'px'; // identik dengan lebar pratinjau & cetak (A4 lanskap)
            return kirimPdfGenerik(element, {
                margin: 6,
                jsPDF: { unit: 'mm', format: 'a4', orientation: 'landscape' }
            }, 'Pembagian_Kelompok_Tahfidz_MUTQIN.pdf').then(() => {
                element.style.display = 'none';
                element.style.width = '';
            });
        }

        async function exportExcelPembagianKelompok() {
            await pastikanXlsx();
            const rows = [];
            let no = 1;
            dapatkanDataKelompokLengkap().forEach(kel => {
                const h = kel.halaqahAsli;
                const guruText = kel.guruText;
                if (kel.siswaList.length === 0) {
                    rows.push({ "No": no++, "Kelompok Ke": kel.nomor, "Kelompok": h, "Ruang": kel.ruang || '-', "Guru Pembimbing": guruText, "Nama Siswa": "(Belum ada siswa)", "Syahadah": "-" });
                } else {
                    kel.siswaList.forEach(s => {
                        rows.push({ "No": no++, "Kelompok Ke": kel.nomor, "Kelompok": h, "Ruang": kel.ruang || '-', "Guru Pembimbing": guruText, "Nama Siswa": s.nama, "Syahadah": syahadahSiswa(s) });
                    });
                }
            });
            const ws = XLSX.utils.json_to_sheet(rows);
            const wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, ws, "Pembagian_Kelompok");
            XLSX.writeFile(wb, "Pembagian_Kelompok_Tahfidz_MUTQIN.xlsx");
        }

        // =========================================================================
        // 8D. FITUR PENGUMUMAN (ADMIN & GURU)
        // =========================================================================
        document.getElementById('formAdminTambahPengumuman').onsubmit = function(e) {
            e.preventDefault();
            const judul = document.getElementById('adminJudulPengumuman').value.trim();
            const target = document.getElementById('adminTargetPengumuman').value;
            const isi = document.getElementById('adminIsiPengumuman').value.trim();
            if (!judul || !isi) return;

            dataPengumuman.unshift({
                id: 'pgm_' + Date.now(),
                tanggal: new Date().toLocaleDateString('id-ID', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }),
                pembuatRole: 'admin',
                pembuatNama: 'Administrator',
                halaqah: 'SEMUA',
                target: target, // 'semua' | 'guru' | 'siswa'
                judul: judul,
                isi: isi
            });
            simpanPengumumanUmum(dataPengumuman[0]);
            this.reset();
            alert('✅ Pengumuman berhasil dipublikasikan!');
        };

        document.getElementById('formGuruTambahPengumuman').onsubmit = function(e) {
            e.preventDefault();
            if (!currentUser || currentUser.role !== 'guru') return;
            const guru = currentUser.data;
            const judul = document.getElementById('guruJudulPengumuman').value.trim();
            const target = document.getElementById('guruTargetPengumuman').value; // 'halaqah' | 'siswa'
            const isi = document.getElementById('guruIsiPengumuman').value.trim();
            if (!judul || !isi) return;

            dataPengumuman.unshift({
                id: 'pgm_' + Date.now(),
                tanggal: new Date().toLocaleDateString('id-ID', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }),
                pembuatRole: 'guru',
                pembuatId: guru.id,
                pembuatNama: `${guru.nama} (${guru.halaqah})`,
                halaqah: guru.halaqah,
                target: target,
                judul: judul,
                isi: isi
            });
            simpanPengumumanHalaqah(dataPengumuman[0]);
            this.reset();
            alert('✅ Pengumuman untuk siswa berhasil diterbitkan!');
        };

        function hapusPengumuman(id) {
            if (!confirm('Hapus pengumuman ini?')) return;
            const umum = dataPengumumanUmum.find(p => p.id === id);
            const halaqah = dataPengumumanHalaqah.find(p => p.id === id);
            if (umum) {
                if (!currentUser || currentUser.role !== 'admin') return window.mutqinToast('🔒 Hanya Administrator dapat menghapus pengumuman ini.');
                removeNode('pengumumanUmum/' + id).catch(pesanGagalSimpan);
            } else if (halaqah) {
                const boleh = currentUser && (currentUser.role === 'admin' || (currentUser.role === 'guru' && currentUser.data && (currentUser.data.id === halaqah.pembuatId || currentUser.data.halaqah === halaqah.halaqah)));
                if (!boleh) return window.mutqinToast('🔒 Anda tidak berhak menghapus pengumuman ini.');
                removeNode('pengumumanHalaqah/' + id).catch(pesanGagalSimpan);
            }
            dataPengumuman = dataPengumuman.filter(p => p.id !== id);
        }

        function labelTargetPengumuman(p) {
            if (p.target === 'semua') return 'Untuk Guru & Siswa';
            if (p.target === 'guru') return 'Khusus Guru Pembimbing';
            if (p.target === 'halaqah') return `Khusus Siswa ${p.halaqah}`;
            return 'Untuk Siswa & Orang Tua';
        }

        function renderPengumumanAdmin() {
            const container = document.getElementById('listPengumumanAdmin');
            if (!container) return;
            container.innerHTML = dataPengumuman.length
                ? dataPengumuman.map(p => `
                    <div class="p-4 rounded-xl border border-slate-200 bg-slate-50 flex flex-col sm:flex-row justify-between items-start gap-3">
                        <div class="space-y-1">
                            <div class="flex flex-wrap items-center gap-2">
                                <span class="text-[10px] font-bold px-2 py-0.5 rounded-full ${p.pembuatRole === 'admin' ? 'bg-purple-100 text-purple-800' : 'bg-emerald-100 text-emerald-800'}">${escapeHtmlMutqin(p.pembuatNama)}</span>
                                <span class="text-[10px] font-semibold px-2 py-0.5 rounded-full bg-amber-100 text-amber-800">${escapeHtmlMutqin(labelTargetPengumuman(p))}</span>
                                <span class="text-[11px] text-slate-400">📅 ${p.tanggal}</span>
                            </div>
                            <h4 class="font-bold text-slate-800 text-sm">${escapeHtmlMutqin(p.judul)}</h4>
                            <p class="text-xs text-slate-600 whitespace-pre-line">${escapeHtmlMutqin(p.isi)}</p>
                        </div>
                        <button onclick="hapusPengumuman('${p.id}')" class="text-red-500 hover:underline text-xs font-bold flex-shrink-0">Hapus</button>
                    </div>
                `).join('')
                : `<p class="text-xs text-slate-400 italic text-center py-4">Belum ada pengumuman yang diterbitkan.</p>`;
        }

        function renderPengumumanGuru() {
            const container = document.getElementById('listPengumumanGuru');
            if (!container || !currentUser || currentUser.role !== 'guru') return;
            const guru = currentUser.data;

            const daftar = dataPengumuman.filter(p =>
                (p.pembuatRole === 'admin' && (p.target === 'semua' || p.target === 'guru')) ||
                (p.pembuatRole === 'guru' && (p.pembuatId === guru.id || p.halaqah === guru.halaqah))
            );

            container.innerHTML = daftar.length
                ? daftar.map(p => `
                    <div class="p-4 rounded-xl border ${p.pembuatRole === 'admin' ? 'border-purple-200 bg-purple-50/40' : 'border-emerald-200 bg-emerald-50/40'} flex flex-col sm:flex-row justify-between items-start gap-3">
                        <div class="space-y-1">
                            <div class="flex flex-wrap items-center gap-2">
                                <span class="text-[10px] font-bold px-2 py-0.5 rounded-full ${p.pembuatRole === 'admin' ? 'bg-purple-600 text-white' : 'bg-emerald-600 text-white'}">${escapeHtmlMutqin(p.pembuatNama)}</span>
                                <span class="text-[10px] font-semibold px-2 py-0.5 rounded-full bg-white border border-slate-200 text-slate-700">${escapeHtmlMutqin(labelTargetPengumuman(p))}</span>
                                <span class="text-[11px] text-slate-500">📅 ${p.tanggal}</span>
                            </div>
                            <h4 class="font-bold text-slate-800 text-sm">${escapeHtmlMutqin(p.judul)}</h4>
                            <p class="text-xs text-slate-700 whitespace-pre-line">${escapeHtmlMutqin(p.isi)}</p>
                        </div>
                        ${p.pembuatRole === 'guru' && p.pembuatId === guru.id
                            ? `<button onclick="hapusPengumuman('${p.id}')" class="text-red-500 hover:underline text-xs font-bold flex-shrink-0">Hapus</button>`
                            : ''
                        }
                    </div>
                `).join('')
                : `<p class="text-xs text-slate-400 italic text-center py-4">Belum ada pengumuman untuk guru maupun siswa.</p>`;
        }

        function renderPengumumanSiswa() {
            const container = document.getElementById('listPengumumanSiswa');
            if (!container || !currentUser || currentUser.role !== 'siswa') return;
            const santri = currentUser.data;

            const daftar = dataPengumuman.filter(p =>
                (p.pembuatRole === 'admin' && (p.target === 'semua' || p.target === 'siswa')) ||
                (p.pembuatRole === 'guru' && (p.target === 'siswa' || p.halaqah === santri.halaqah))
            );

            container.innerHTML = daftar.length
                ? daftar.map(p => `
                    <div class="p-3.5 rounded-xl border ${p.pembuatRole === 'admin' ? 'border-amber-200 bg-amber-50/50' : 'border-emerald-200 bg-emerald-50/50'} space-y-1">
                        <div class="flex flex-wrap items-center justify-between gap-2">
                            <span class="text-[10px] font-bold px-2 py-0.5 rounded-full ${p.pembuatRole === 'admin' ? 'bg-amber-600 text-white' : 'bg-emerald-600 text-white'}">Dari: ${escapeHtmlMutqin(p.pembuatNama)}</span>
                            <span class="text-[10px] text-slate-500">📅 ${p.tanggal}</span>
                        </div>
                        <h4 class="font-bold text-slate-800 text-sm">${escapeHtmlMutqin(p.judul)}</h4>
                        <p class="text-xs text-slate-700 whitespace-pre-line">${escapeHtmlMutqin(p.isi)}</p>
                    </div>
                `).join('')
                : `<p class="text-xs text-slate-400 italic text-center py-3">Belum ada pengumuman terbaru.</p>`;
        }

        // =========================================================================
        // 8E. LEMBAR PENILAIAN UJIAN KENAIKAN & EXPORT PDF (GURU)
        // =========================================================================
        function buatDaftarSuratDefaultUjian(jumlah = 11) {
            return Array.from({ length: jumlah }, () => ({ surat: '', nilai: '' }));
        }

        function normalisasiBarisUjian(rawBaris) {
            return (rawBaris || []).map(item => {
                if (Array.isArray(item.daftarSurat) && item.daftarSurat.length > 0) {
                    return {
                        santriId: item.santriId || '',
                        nama: item.nama || '',
                        syahadah: normalisasiSyahadah(item.syahadah),
                        syahadahTujuan: item.syahadahTujuan || '',
                        daftarSurat: item.daftarSurat.map(itemSurat => ({
                            surat: bersihNomorSurah(itemSurat.surat),
                            nilai: itemSurat.nilai !== undefined ? itemSurat.nilai : ''
                        })),
                        status: item.status || '',
                        statusManual: item.statusManual === true
                    };
                }
                const list = buatDaftarSuratDefaultUjian(11);
                if (item.surat) list[0].surat = bersihNomorSurah(item.surat);
                return {
                    santriId: item.santriId || '',
                    nama: item.nama || '',
                    syahadah: normalisasiSyahadah(item.syahadah),
                    syahadahTujuan: item.syahadahTujuan || '',
                    daftarSurat: list,
                    status: item.status || '',
                    statusManual: item.statusManual === true
                };
            });
        }

        function cariSantriUntukBarisUjian(row) {
            if (row.santriId) {
                const byId = dataSantri.find(s => s.id === row.santriId);
                if (byId) return byId;
            }
            const nama = String(row.nama || '').trim().toLowerCase();
            if (!nama) return null;
            return dataSantri.find(s => String(s.nama || '').trim().toLowerCase() === nama) || null;
        }

        function inisialisasiUjianKenaikanGuru() {
            if (!currentUser || currentUser.role !== 'guru') return;
            const guru = currentUser.data;
            const storageKey = 'mutqin_ujian_' + guru.id;
            const tersimpan = localStorage.getItem(storageKey);

            if (tersimpan) {
                try {
                    const parsed = JSON.parse(tersimpan);
                    document.getElementById('ujianGuruPengampu').value = parsed.pengampu || guru.nama;
                    document.getElementById('ujianLevel').value = parsed.level || guru.halaqah;
                    document.getElementById('ujianTempatTanggal').value = parsed.tempatTanggal || 'Kotagajah, ';
                    document.getElementById('ujianNamaPenguji').value = parsed.penguji || '';
                    opsiRataUjian = parsed.tampilRata === true;
                    document.getElementById('ujianTampilRata').checked = opsiRataUjian;
                    document.getElementById('ujianAutoSyahadah').checked = parsed.autoSyahadah !== false;
                    barisUjianKenaikan = normalisasiBarisUjian(parsed.baris);
                    ujianSiswaDiabaikan = new Set(parsed.diabaikan || []);
                    tsDraftUjianLokal = Number(parsed.disimpanPada) || 0;
                    barisUjianKenaikan.forEach(row => {
                        const s = cariSantriUntukBarisUjian(row);
                        if (s) { row.santriId = s.id; row.syahadah = syahadahSiswa(s); }
                    });
                } catch (e) {
                    muatSiswaKeLembarUjian(true);
                }
            } else {
                muatSiswaKeLembarUjian(true);
            }
            terapkanTanggalHariIniUjian(); // tanggal default = hari ini (tempat dipertahankan)
            segarkanBarisUjianDariSantri(); // selaraskan lembar dengan data siswa terbaru (termasuk siswa baru dari admin)
            renderTabelUjianKenaikan();
            pantauDraftUjianGuru(); // aktifkan sinkronisasi draft ujian ke database (real-time antar perangkat)
        }

        function muatSiswaKeLembarUjian(tanpaKonfirmasi = false) {
            if (!currentUser || currentUser.role !== 'guru') return;
            if (!tanpaKonfirmasi && barisUjianKenaikan.length > 0) {
                if (!confirm('Muat ulang daftar nama siswa bimbingan Anda ke tabel ujian?')) return;
            }
            const guru = currentUser.data;
            document.getElementById('ujianGuruPengampu').value = guru.nama;
            document.getElementById('ujianLevel').value = guru.halaqah;
            if (!document.getElementById('ujianTempatTanggal').value) {
                document.getElementById('ujianTempatTanggal').value = 'Kotagajah, ' + new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });
            }

            const santriBimbingan = dataSantri.filter(s => s.halaqah === guru.halaqah);
            // Muat ulang eksplisit: kembali ke tampilan daftar & izinkan siswa yang pernah dihapus dimuat lagi
            navigasiDaftar.ujian = 'daftar';
            navigasiDaftar.ujianKey = null;
            ujianSiswaDiabaikan.clear();
            barisUjianKenaikan = santriBimbingan.map(s => ({
                santriId: s.id,
                nama: s.nama,
                syahadah: syahadahSiswa(s),
                daftarSurat: buatDaftarSuratDefaultUjian(11),
                status: ''
            }));

            // Jika belum ada siswa terdaftar di halaqah, sediakan 1 baris siap isi dengan 11 kolom surat
            if (barisUjianKenaikan.length === 0) {
                barisUjianKenaikan.push({
                    santriId: '',
                    nama: '',
                    syahadah: DAFTAR_SYAHADAH[0],
                    daftarSurat: buatDaftarSuratDefaultUjian(11),
                    status: ''
                });
            }

            simpanDraftUjianGuru();
            renderTabelUjianKenaikan();
        }

        function simpanDraftUjianGuru() {
            if (!currentUser || currentUser.role !== 'guru') return;
            const isiDraft = {
                pengampu: document.getElementById('ujianGuruPengampu').value,
                level: document.getElementById('ujianLevel').value,
                tempatTanggal: document.getElementById('ujianTempatTanggal').value,
                penguji: document.getElementById('ujianNamaPenguji').value,
                tampilRata: opsiRataUjian === true,
                autoSyahadah: document.getElementById('ujianAutoSyahadah') ? document.getElementById('ujianAutoSyahadah').checked : true,
                baris: barisUjianKenaikan,
                diabaikan: Array.from(ujianSiswaDiabaikan),
                disimpanPada: Date.now()
            };
            const storageKey = 'mutqin_ujian_' + currentUser.data.id;
            try { localStorage.setItem(storageKey, JSON.stringify(isiDraft)); } catch (e) { /* penyimpanan penuh — draft lokal gagal, lanjut ke database */ }
            tsDraftUjianLokal = isiDraft.disimpanPada;
            jadwalkanSimpanDraftUjianFirebase(); // setiap input otomatis masuk ke database (debounce)
        }

        // ===== SINKRONISASI DRAFT UJIAN KE DATABASE (FIREBASE) =====
        // Setiap isian lembar ujian (nama, surat, nilai, hasil, kop) otomatis tersimpan ke database
        // pada path terpisah 'mutqin_draft_ujian/<idGuru>' sehingga menu lain & perangkat lain tidak
        // terganggu. localStorage tetap ditulis sebagai cadangan saat perangkat offline.
        function kunciPathDraftUjianGuru(idGuru) {
            return String(idGuru || '').replace(/[.$#\[\]\/]/g, '');
        }

        function jadwalkanSimpanDraftUjianFirebase() {
            if (!currentUser || currentUser.role !== 'guru') return;
            clearTimeout(timerDraftUjianFirebase);
            timerDraftUjianFirebase = setTimeout(simpanDraftUjianFirebaseSekarang, 700);
        }

        function simpanDraftUjianFirebaseSekarang() {
            clearTimeout(timerDraftUjianFirebase);
            timerDraftUjianFirebase = null;
            if (!currentUser || currentUser.role !== 'guru') return;
            try {
                const raw = localStorage.getItem('mutqin_ujian_' + currentUser.data.id);
                if (!raw) return;
                const draft = JSON.parse(raw);
                draft.disimpanPada = tsDraftUjianLokal || Date.now();
                authMod.dbRef('draftUjian/' + kunciPathDraftUjianGuru(currentUser.data.id)).set(draft).catch(() => { /* izin/koneksi ditolak — draft lokal tetap aman */ });
            } catch (e) { /* gagal menulis draft ke database — draft lokal tetap aman */ }
        }

        // Terapkan draft ujian yang datang dari database (sesi sebelumnya / perangkat lain)
        function terapkanDraftUjianMasuk(parsed) {
            if (!currentUser || currentUser.role !== 'guru' || !parsed || typeof parsed !== 'object') return;
            const panel = document.getElementById('panelGuruUjian');
            const aktif = document.activeElement;
            // Jangan ganggu saat guru sedang mengetik di panel ujian (fokus & isian terakhir dilindungi)
            if (panel && aktif && panel.contains(aktif) && ['INPUT', 'SELECT', 'TEXTAREA'].indexOf(aktif.tagName) !== -1) return;
            const elPengampu = document.getElementById('ujianGuruPengampu');
            if (!elPengampu) return;
            elPengampu.value = parsed.pengampu || '';
            document.getElementById('ujianLevel').value = parsed.level || '';
            document.getElementById('ujianTempatTanggal').value = parsed.tempatTanggal || '';
            document.getElementById('ujianNamaPenguji').value = parsed.penguji || '';
            opsiRataUjian = parsed.tampilRata === true;
            document.getElementById('ujianTampilRata').checked = opsiRataUjian;
            document.getElementById('ujianAutoSyahadah').checked = parsed.autoSyahadah !== false;
            barisUjianKenaikan = normalisasiBarisUjian(parsed.baris);
            ujianSiswaDiabaikan = new Set(parsed.diabaikan || []);
            barisUjianKenaikan.forEach(row => {
                const s = cariSantriUntukBarisUjian(row);
                if (s) { row.santriId = s.id; row.syahadah = syahadahSiswa(s); }
            });
            segarkanBarisUjianDariSantri(); // selaraskan dengan data siswa terbaru lalu perbarui tampilan
        }

        // Pantau draft ujian guru aktif di database: draft terbaru otomatis dimuat & mengikuti
        // perubahan antar perangkat tanpa refresh halaman. Tulisan perangkat ini sendiri diabaikan
        // (gema) melalui perbandingan timestamp agar yang sedang diketik tidak tertimpa.
        function pantauDraftUjianGuru() {
            if (!currentUser || currentUser.role !== 'guru') return;
            lepasPantauDraftUjianGuru();
            const ref = authMod.dbRef('draftUjian/' + kunciPathDraftUjianGuru(currentUser.data.id));
            draftUjianRefGuru = ref;
            ref.on('value', (snapshot) => {
                const val = snapshot.val();
                if (!val || typeof val !== 'object') return;
                const ts = Number(val.disimpanPada) || 0;
                if (ts <= tsDraftUjianLokal) return; // gema tulisan sendiri / draft lebih lama — abaikan
                tsDraftUjianLokal = ts;
                terapkanDraftUjianMasuk(val);
            }, () => { /* izin baca draft tidak tersedia — aplikasi lanjut dengan draft lokal */ });
        }

        function lepasPantauDraftUjianGuru() {
            if (draftUjianRefGuru) { try { draftUjianRefGuru.off(); } catch (e) { /* abaikan */ } draftUjianRefGuru = null; }
        }

        function ubahOpsiRataUjian(aktif) {
            opsiRataUjian = aktif === true;
            simpanDraftUjianGuru();
            renderTabelUjianKenaikan();
            window.mutqinToast(opsiRataUjian ? '✅ Rata-rata ditampilkan.' : 'ℹ️ Rata-rata disembunyikan (default).');
        }

        // Kriteria indikator warna nilai ujian: hijau >= 75 (lulus/Naik), kuning 60-74 (Menetap),
        // merah < 60 (perlu banyak perbaikan). Tanpa nilai = netral.
        function kelasWarnaNilaiUjian(nilai) {
            if (nilai === '' || nilai === undefined || nilai === null || isNaN(Number(nilai))) return 'border-slate-300 bg-white text-slate-700';
            const n = Number(nilai);
            if (n < 60) return 'border-rose-400 bg-rose-50 text-rose-700';
            if (n < 75) return 'border-amber-400 bg-amber-50 text-amber-700';
            return 'border-emerald-400 bg-emerald-50 text-emerald-700';
        }

        function kelasSelectStatusUjian(status) {
            return status === 'Naik'
                ? 'border-emerald-300 bg-emerald-50 text-emerald-700'
                : status === 'Menetap'
                    ? 'border-amber-300 bg-amber-50 text-amber-700'
                    : 'border-slate-300 bg-white text-slate-600';
        }

        // Status kenaikan otomatis: ada satu saja nilai < 75 -> Menetap; semua >= 75 -> Naik.
        // Pilihan penguji (manual) tetap dihormati sampai ia mengubahnya sendiri.
        function otomatisasiStatusUjian(siswaIdx) {
            const row = barisUjianKenaikan[siswaIdx];
            if (!row) return;
            const angka = (row.daftarSurat || [])
                .map(x => (x.nilai !== '' && x.nilai !== undefined && !isNaN(Number(x.nilai))) ? Number(x.nilai) : null)
                .filter(v => v !== null);
            if (!angka.length) return;
            if (row.statusManual === true) return;
            const statusBaru = angka.some(v => v < 75) ? 'Menetap' : 'Naik';
            if (row.status !== statusBaru) {
                row.status = statusBaru;
                if (statusBaru !== 'Naik') row.syahadahTujuan = '';
            }
            const sel = document.getElementById('statusUjian_' + siswaIdx);
            if (sel) {
                sel.value = row.status;
                sel.className = `w-full border rounded-lg px-2.5 py-2 text-xs font-bold outline-none focus:ring-2 focus:ring-emerald-500 ${kelasSelectStatusUjian(row.status)}`;
            }
            updateStatistikUjian();
        }

        function tanggalHariIniPanjang() {
            return new Date().toLocaleDateString('id-ID', { day: '2-digit', month: 'long', year: 'numeric' });
        }

        // Saat lembar ujian dibuka: tanggal otomatis HARI INI; tempat yang tersimpan dipertahankan;
        // guru tetap bebas mengedit kolom ini secara manual setelahnya.
        function terapkanTanggalHariIniUjian() {
            const el = document.getElementById('ujianTempatTanggal');
            if (!el) return;
            const isiLama = (el.value || '').trim();
            const tempat = isiLama.includes(',') ? isiLama.split(',')[0].trim() : isiLama;
            const tempatBawaan = (typeof pengaturanTasmi === 'object' && pengaturanTasmi && pengaturanTasmi.tempat) ? pengaturanTasmi.tempat : 'Kotagajah';
            el.value = (tempat || tempatBawaan) + ', ' + tanggalHariIniPanjang();
        }

        // Pastikan indeks form detail masih menunjuk baris yang benar setelah baris lain dihapus
        // secara real-time (indeks bisa bergeser saat guru sedang mengisi form).
        function indeksBarisUjianAman(idx) {
            if (navigasiDaftar.ujian === 'detail' && navigasiDaftar.ujianKey !== null && navigasiDaftar.ujianKey !== undefined) {
                const idxKunci = indeksBarisUjianDariKunci(navigasiDaftar.ujianKey);
                if (idxKunci !== -1 && idxKunci !== idx) return idxKunci;
            }
            return idx;
        }

        function updateBarisUjian(idx, field, val) {
            idx = indeksBarisUjianAman(idx);
            if (barisUjianKenaikan[idx]) {
                if (field === 'status') barisUjianKenaikan[idx].statusManual = true; // pilihan manual penguji
                barisUjianKenaikan[idx][field] = val;
                if (field === 'nama') {
                    const s = cariSantriUntukBarisUjian(barisUjianKenaikan[idx]);
                    if (s) {
                        barisUjianKenaikan[idx].santriId = s.id;
                        barisUjianKenaikan[idx].syahadah = syahadahSiswa(s);
                    } else {
                        barisUjianKenaikan[idx].santriId = '';
                    }
                }
                simpanDraftUjianGuru();
                updateStatistikUjian();
            }
        }

        function updateSuratUjianSiswa(siswaIdx, suratIdx, field, val) {
            siswaIdx = indeksBarisUjianAman(siswaIdx);
            if (barisUjianKenaikan[siswaIdx] && barisUjianKenaikan[siswaIdx].daftarSurat[suratIdx]) {
                barisUjianKenaikan[siswaIdx].daftarSurat[suratIdx][field] = val;
                if (field === 'nilai') {
                    // Indikator warna langsung pada kolom nilai (fokus pengisian tidak hilang)
                    const elNilai = document.getElementById(`nilaiUjian_${siswaIdx}_${suratIdx}`);
                    if (elNilai) elNilai.className = `w-16 flex-shrink-0 border rounded-lg px-1.5 py-1.5 text-xs text-center font-bold focus:ring-2 focus:ring-emerald-500 outline-none ${kelasWarnaNilaiUjian(barisUjianKenaikan[siswaIdx].daftarSurat[suratIdx].nilai)}`;
                    otomatisasiStatusUjian(siswaIdx);
                }
                simpanDraftUjianGuru();
                hitungRataUjianDom(siswaIdx);
            }
        }

        function hitungRataUjianSiswa(daftarSurat) {
            const angkaValid = (daftarSurat || [])
                .map(s => s.nilai !== '' && !isNaN(Number(s.nilai)) ? Number(s.nilai) : null)
                .filter(v => v !== null);
            if (!angkaValid.length) return null;
            const total = angkaValid.reduce((a, b) => a + b, 0);
            return (total / angkaValid.length).toFixed(1);
        }

        function hitungRataUjianDom(siswaIdx) {
            const el = document.getElementById(`rataUjianSiswa_${siswaIdx}`);
            if (!el || !barisUjianKenaikan[siswaIdx]) return;
            const rata = hitungRataUjianSiswa(barisUjianKenaikan[siswaIdx].daftarSurat);
            el.innerText = rata !== null ? `Rata-rata: ${rata}` : 'Rata-rata: -';
        }

        function tambahSuratPadaSiswaUjian(siswaIdx) {
            if (!barisUjianKenaikan[siswaIdx]) return;
            barisUjianKenaikan[siswaIdx].daftarSurat.push({ surat: '', nilai: '' });
            simpanDraftUjianGuru();
            renderTabelUjianKenaikan();
        }

        function hapusSuratPadaSiswaUjian(siswaIdx, suratIdx) {
            if (!barisUjianKenaikan[siswaIdx]) return;
            if (barisUjianKenaikan[siswaIdx].daftarSurat.length <= 1) {
                barisUjianKenaikan[siswaIdx].daftarSurat[0] = { surat: '', nilai: '' };
            } else {
                barisUjianKenaikan[siswaIdx].daftarSurat.splice(suratIdx, 1);
            }
            simpanDraftUjianGuru();
            renderTabelUjianKenaikan();
        }

        function tambahBarisUjianKenaikan() {
            barisUjianKenaikan.push({
                santriId: '',
                nama: '',
                syahadah: DAFTAR_SYAHADAH[0],
                daftarSurat: buatDaftarSuratDefaultUjian(11),
                status: ''
            });
            simpanDraftUjianGuru();
            bukaDetailUjian(barisUjianKenaikan.length - 1); // langsung buka form siswa baru
        }

        function hapusBarisUjianKenaikan(idx) {
            const row = barisUjianKenaikan[idx];
            if (row && row.santriId) ujianSiswaDiabaikan.add(row.santriId); // agar tidak dimuat ulang otomatis
            barisUjianKenaikan.splice(idx, 1);
            navigasiDaftar.ujian = 'daftar';
            navigasiDaftar.ujianKey = null;
            simpanDraftUjianGuru();
            renderTabelUjianKenaikan();
        }

        function updateStatistikUjian() {
            const elSiswa = document.getElementById('ujianStatSiswa');
            if (!elSiswa) return;
            elSiswa.innerText = barisUjianKenaikan.length;
            document.getElementById('ujianStatNaik').innerText = barisUjianKenaikan.filter(r => r.status === 'Naik').length;
            document.getElementById('ujianStatMenetap').innerText = barisUjianKenaikan.filter(r => r.status === 'Menetap').length;
        }

        // ===== LEMBAR UJIAN KENAIKAN: DAFTAR SISWA DULU -> KLIK -> FORM NILAI =====
        // Daftar ringan berisi nama + status; form lengkap (surat, nilai, hasil) hanya terbuka
        // untuk satu siswa yang diklik. Semua fitur lama tetap tersedia pada form tersebut.
        function renderTabelUjianKenaikan() {
            const wadah = document.getElementById('listUjianKenaikan');
            if (!wadah) return;
            updateStatistikUjian();
            // Jangan bangun ulang saat pengguna sedang mengetik (fokus & kursor tidak boleh hilang);
            // nilai & nama sudah disimpan langsung oleh handler input.
            if (wadah.contains(document.activeElement) && document.activeElement.tagName === 'INPUT') return;

            const kataKunci = (document.getElementById('ujianCariSiswa')?.value || '').trim().toLowerCase();

            if (!barisUjianKenaikan.length) {
                wadah.innerHTML = `<div class="text-center text-xs text-slate-400 italic py-8 bg-slate-50 border border-dashed border-slate-300 rounded-xl">Belum ada baris siswa. Tekan "🔄 Isi Otomatis Siswa Saya" di atas atau tombol "+ Tambah Siswa" di bawah.</div>`;
                return;
            }

            // MODE DETAIL: form pengisian lengkap untuk satu siswa yang dipilih
            if (navigasiDaftar.ujian === 'detail') {
                const idx = indeksBarisUjianDariKunci(navigasiDaftar.ujianKey);
                if (idx !== -1) {
                    wadah.innerHTML = htmlDetailUjian(idx);
                    return;
                }
                navigasiDaftar.ujian = 'daftar';
                navigasiDaftar.ujianKey = null;
            }

            const daftarTampil = barisUjianKenaikan
                .map((row, idx) => ({ row: row, idx: idx }))
                .filter(item => !kataKunci || (item.row.nama || '').toLowerCase().includes(kataKunci));
            if (!daftarTampil.length) {
                wadah.innerHTML = `<div class="text-center text-xs text-slate-400 italic py-8 bg-slate-50 border border-dashed border-slate-300 rounded-xl">Nama siswa yang dicari tidak ditemukan pada lembar ujian.</div>`;
                return;
            }
            wadah.innerHTML = htmlDaftarUjian(daftarTampil);
        }

        // Daftar siswa lembar ujian: nama besar, badge syahadah, hasil (Naik/Menetap), jumlah surat
        function htmlDaftarUjian(daftarTampil) {
            return `
                <p class="text-[11px] text-slate-500 italic">Ketuk nama siswa untuk membuka form pengisian surat &amp; nilai ujian.</p>
                <div class="space-y-2.5">
                ${daftarTampil.map(item => {
                    const idx = item.idx;
                    const row = item.row;
                    const santri = cariSantriUntukBarisUjian(row);
                    const syahadahAwal = santri ? syahadahSiswa(santri) : normalisasiSyahadah(row.syahadah);
                    const rata = hitungRataUjianSiswa(row.daftarSurat);
                    const jumlahSurat = Array.isArray(row.daftarSurat) ? row.daftarSurat.length : 0;
                    const terisi = (row.daftarSurat || []).filter(x => (x.surat || '').trim() !== '' || (x.nilai !== '' && x.nilai !== undefined)).length;
                    const kelasStatus = row.status === 'Naik' ? 'bg-emerald-600 text-white' : row.status === 'Menetap' ? 'bg-amber-500 text-white' : 'bg-slate-200 text-slate-600';
                    return `
                    <button type="button" onclick="bukaDetailUjian(${idx})" class="w-full text-left border-2 border-slate-200 hover:border-emerald-400 bg-white rounded-2xl p-3.5 sm:p-4 flex items-center gap-3 shadow-sm transition kartu-masuk">
                        <span class="w-10 h-10 flex-shrink-0 rounded-xl bg-emerald-600 text-white font-black text-sm flex items-center justify-center">${idx + 1}</span>
                        <span class="flex-grow min-w-0">
                            <span class="block text-base font-black text-slate-800 truncate">${escapeHtmlMutqin(row.nama) || '<span class="text-slate-400 italic font-semibold">(nama kosong)</span>'}</span>
                            <span class="flex flex-wrap items-center gap-1.5 mt-1">
                                ${badgeSyahadahHtml(syahadahAwal)}
                                <span class="text-xs text-slate-500">${escapeHtmlMutqin(santri ? santri.halaqah : 'belum terhubung data siswa')}</span>
                                <span class="px-2.5 py-0.5 rounded-full text-[11px] font-bold ${kelasStatus}">${escapeHtmlMutqin(row.status || 'Belum diisi')}</span>
                            </span>
                        </span>
                        <span class="text-right flex-shrink-0">
                            <span class="block text-[11px] text-slate-500">${terisi}/${jumlahSurat} surat</span>
                            ${opsiRataUjian ? `<span class="block text-xs font-bold text-emerald-700">${rata !== null ? 'Rata: ' + rata : 'Rata: -'}</span>` : ''}
                            <span class="block text-emerald-600 font-black text-lg leading-none mt-0.5">›</span>
                        </span>
                    </button>`;
                }).join('')}
                </div>
            `;
        }

        // Form lengkap satu siswa (kartu lama) + tombol aksi khusus halaman detail
        function htmlDetailUjian(idx) {
            return `
                <div class="flex flex-col sm:flex-row flex-wrap gap-2">
                    <button type="button" onclick="kembaliKeDaftarUjian()" class="bg-slate-200 hover:bg-slate-300 text-slate-700 font-bold px-4 py-3 rounded-xl text-sm">← Kembali ke Daftar Siswa</button>
                    <button type="button" onclick="simpanSiswaSatuUjian(${idx})" class="bg-emerald-600 hover:bg-emerald-700 text-white font-bold px-4 py-3 rounded-xl text-sm shadow-sm">💾 Simpan Siswa Ini ke Database</button>
                    <button type="button" onclick="perbaruiSuratSemuaSiswaUjian(${idx})" class="bg-blue-600 hover:bg-blue-700 text-white font-bold px-4 py-3 rounded-xl text-sm shadow-sm">📋 Perbarui Surat Semua Siswa</button>
                    <button type="button" onclick="hapusBarisUjianKenaikan(${idx})" class="bg-rose-50 hover:bg-rose-100 border border-rose-200 text-rose-600 font-bold px-4 py-3 rounded-xl text-sm">🗑️ Hapus Baris</button>
                </div>
                ${htmlKartuUjian(idx)}
                <p class="text-[11px] text-slate-500 italic">* "📋 Perbarui Surat Semua Siswa" menyalin daftar surat &amp; nilai milik siswa ini ke seluruh siswa pada kelompok bimbingan Anda di lembar ujian ini.</p>
            `;
        }

        // Kartu pengisian lengkap satu siswa ujian (semua fitur lama dipertahankan)
        function htmlKartuUjian(idx) {
            const row = barisUjianKenaikan[idx];
            const listSurat = Array.isArray(row.daftarSurat) && row.daftarSurat.length ? row.daftarSurat : buatDaftarSuratDefaultUjian(11);
            const rataAwal = hitungRataUjianSiswa(listSurat);
            const warnaStatus = row.status === 'Naik'
                ? 'border-emerald-300 bg-emerald-50 text-emerald-700'
                : row.status === 'Menetap'
                    ? 'border-amber-300 bg-amber-50 text-amber-700'
                    : 'border-slate-300 bg-white text-slate-600';
            const santriTerhubung = cariSantriUntukBarisUjian(row);
            const syahadahAwal = santriTerhubung ? syahadahSiswa(santriTerhubung) : normalisasiSyahadah(row.syahadah);
            const syahadahTujuan = row.status === 'Naik'
                ? (row.syahadahTujuan ? normalisasiSyahadah(row.syahadahTujuan) : syahadahBerikutnya(syahadahAwal))
                : syahadahAwal;
            const opsiLompatSyahadah = DAFTAR_SYAHADAH.slice(DAFTAR_SYAHADAH.indexOf(syahadahAwal) + 1);

            return `
                    <div class="border border-slate-200 rounded-2xl bg-white shadow-sm kartu-masuk">
                        <!-- KEPALA KARTU SISWA (tanpa overflow-hidden agar dropdown pilih surat tidak terpotong) -->
                        <div class="bg-slate-50 border-b border-slate-200 p-3 flex flex-col lg:flex-row lg:items-end gap-2.5 rounded-t-2xl">
                            <div class="flex items-center gap-2.5 flex-grow min-w-0">
                                <span class="w-8 h-8 flex-shrink-0 rounded-xl bg-emerald-600 text-white font-black text-xs flex items-center justify-center">${idx + 1}</span>
                                <div class="flex-grow min-w-0">
                                    <label class="block text-[10px] font-bold uppercase tracking-wide text-slate-500 mb-0.5">Nama Siswa</label>
                                    <input type="text" value="${escapeHtmlMutqin(row.nama)}" oninput="updateBarisUjian(${idx}, 'nama', this.value)" placeholder="Ketik nama siswa..." class="w-full border border-slate-300 rounded-lg px-2.5 py-2 text-sm bg-white font-bold text-slate-800 focus:ring-2 focus:ring-emerald-500 outline-none">
                                    <div class="flex flex-wrap items-center gap-1.5 mt-1.5">
                                        ${badgeSyahadahHtml(syahadahAwal)}
                                        <span class="text-[10px] text-slate-400">→</span>
                                        ${badgeSyahadahHtml(syahadahTujuan)}
                                        ${santriTerhubung ? `<span class="text-[10px] text-slate-400">(${escapeHtmlMutqin(santriTerhubung.halaqah)})</span>` : `<span class="text-[10px] text-amber-600 font-semibold">belum terhubung data siswa</span>`}
                                    </div>
                                    ${row.status === 'Naik' && opsiLompatSyahadah.length ? `
                                    <div class="mt-1.5 sm:w-56">
                                        <label class="block text-[10px] font-bold uppercase tracking-wide text-slate-500 mb-0.5">Opsi Lompat Level Syahadah</label>
                                        <select onchange="updateBarisUjian(${idx}, 'syahadahTujuan', this.value)" class="w-full border border-emerald-300 rounded-lg px-2 py-1.5 text-xs bg-white font-bold text-emerald-800 focus:ring-2 focus:ring-emerald-500 outline-none">
                                            <option value="" ${!row.syahadahTujuan ? 'selected' : ''}>Otomatis naik 1 level (${syahadahBerikutnya(syahadahAwal)})</option>
                                            ${opsiLompatSyahadah.map(s => `<option value="${s}" ${row.syahadahTujuan === s ? 'selected' : ''}>Lompat ke ${s}</option>`).join('')}
                                        </select>
                                    </div>` : ''}
                                </div>
                            </div>
                            <div class="grid grid-cols-2 sm:flex sm:items-end gap-2 lg:flex-shrink-0">
                                <div class="col-span-2 sm:w-44">
                                    <label class="block text-[10px] font-bold uppercase tracking-wide text-slate-500 mb-0.5">Hasil Ujian</label>
                                    <select id="statusUjian_${idx}" onchange="updateBarisUjian(${idx}, 'status', this.value); if (this.value !== 'Naik') updateBarisUjian(${idx}, 'syahadahTujuan', ''); renderTabelUjianKenaikan()" class="w-full border rounded-lg px-2.5 py-2 text-xs font-bold outline-none focus:ring-2 focus:ring-emerald-500 ${warnaStatus}">
                                        <option value="" ${row.status === '' ? 'selected' : ''}>-- Pilih / Kosongkan --</option>
                                        <option value="Naik" ${row.status === 'Naik' ? 'selected' : ''}>Naik</option>
                                        <option value="Menetap" ${row.status === 'Menetap' ? 'selected' : ''}>Menetap</option>
                                    </select>
                                </div>
                                <div class="flex items-center gap-2 sm:pb-1">
                                    <span class="text-[11px] text-slate-500 whitespace-nowrap">Total: <strong class="text-slate-700">${listSurat.length}</strong> surat</span>
                                </div>
                                <div class="flex items-center justify-end gap-2 sm:pb-0.5">
                                    ${opsiRataUjian ? `<span id="rataUjianSiswa_${idx}" class="text-[11px] font-bold text-emerald-700 bg-emerald-50 border border-emerald-200 px-2 py-1 rounded-lg whitespace-nowrap">${rataAwal !== null ? 'Rata-rata: ' + rataAwal : 'Rata-rata: -'}</span>` : ''}
                                </div>
                            </div>
                        </div>

                        <!-- DAFTAR SURAT & NILAI (GRID RESPONSIF) -->
                        <div class="p-3">
                            <div class="flex items-center justify-between gap-2 mb-2">
                                <span class="text-[10px] font-bold uppercase tracking-wide text-slate-500">Daftar Surat &amp; Nilai Angka</span>
                                <button type="button" onclick="tambahSuratPadaSiswaUjian(${idx})" class="inline-flex items-center gap-1 text-[11px] font-bold text-emerald-700 bg-emerald-50 hover:bg-emerald-100 border border-emerald-200 px-2.5 py-1.5 rounded-lg transition">+ Tambah Surat</button>
                            </div>
                            <div class="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-3 gap-2">
                                ${listSurat.map((itemSurat, sIdx) => `
                                    <div class="flex items-center gap-1.5 bg-slate-50/70 border border-slate-200 rounded-xl p-1.5">
                                        <span class="text-[10px] font-bold text-slate-400 w-5 text-right flex-shrink-0">${sIdx + 1}.</span>
                                        <div class="flex-grow relative min-w-0">
                                            <input type="text" value="${escapeHtmlMutqin(itemSurat.surat)}" oninput="updateSuratUjianSiswa(${idx}, ${sIdx}, 'surat', this.value); tampilkanDropdownSurahUjian(this, ${idx}, ${sIdx})" onfocus="tampilkanDropdownSurahUjian(this, ${idx}, ${sIdx})" placeholder="Ketik / pilih nama surat..." autocomplete="off" class="w-full border border-slate-300 rounded-lg px-2 py-1.5 text-xs bg-white focus:ring-2 focus:ring-emerald-500 outline-none">
                                            <div id="dropdownSurahUjian_${idx}_${sIdx}" class="absolute left-0 right-0 top-full mt-1 bg-white border border-slate-300 rounded-lg shadow-lg z-30 max-h-48 overflow-y-auto hidden"></div>
                                        </div>
                                        <input type="number" min="0" max="100" inputmode="numeric" value="${itemSurat.nilai !== undefined && itemSurat.nilai !== '' ? itemSurat.nilai : ''}" oninput="updateSuratUjianSiswa(${idx}, ${sIdx}, 'nilai', this.value)" placeholder="Nilai" id="nilaiUjian_${idx}_${sIdx}" title="Indikator: hijau ≥75 (Naik) • kuning 60-74 • merah <60" class="w-16 flex-shrink-0 border rounded-lg px-1.5 py-1.5 text-xs text-center font-bold focus:ring-2 focus:ring-emerald-500 outline-none ${kelasWarnaNilaiUjian(itemSurat.nilai)}">
                                        <button type="button" onclick="hapusSuratPadaSiswaUjian(${idx}, ${sIdx})" title="Kurangi Surat Ini" class="w-7 h-7 flex-shrink-0 rounded-lg bg-rose-50 hover:bg-rose-100 text-rose-600 font-bold text-sm border border-rose-200 leading-none">−</button>
                                    </div>
                                `).join('')}
                            </div>
                            <p class="text-[10px] text-slate-500 mt-1.5">Indikator nilai: <span class="font-bold text-emerald-700">hijau ≥ 75 (Naik)</span> • <span class="font-bold text-amber-700">kuning 60-74 (Menetap)</span> • <span class="font-bold text-rose-700">merah &lt; 60</span>. Status kenaikan terisi otomatis mengikuti nilai &amp; tetap bisa diubah manual.</p>
                        </div>
                    </div>
            `;
        }

        function bukaDetailUjian(idx) {
            if (!barisUjianKenaikan[idx]) return;
            navigasiDaftar.ujian = 'detail';
            navigasiDaftar.ujianKey = kunciBarisUjian(barisUjianKenaikan[idx], idx);
            renderTabelUjianKenaikan();
            const wadah = document.getElementById('listUjianKenaikan');
            if (wadah) wadah.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
        }

        function kembaliKeDaftarUjian() {
            navigasiDaftar.ujian = 'daftar';
            navigasiDaftar.ujianKey = null;
            renderTabelUjianKenaikan();
        }

        // Poin 4: terapkan daftar surat & nilai satu siswa ke seluruh siswa kelompok bimbingan
        function perbaruiSuratSemuaSiswaUjian(idx) {
            const sumber = barisUjianKenaikan[idx];
            if (!sumber) return;
            const adaIsi = (sumber.daftarSurat || []).some(x => (x.surat || '').trim() !== '' || (x.nilai !== '' && x.nilai !== undefined));
            if (!adaIsi) return alert('Isi dulu daftar surat/nilai pada siswa ini sebelum menerapkannya ke semua siswa.');
            const lain = barisUjianKenaikan.length - 1;
            if (lain < 1) return alert('Belum ada siswa lain pada lembar ujian.');
            if (!confirm(`Terapkan daftar surat & nilai milik "${sumber.nama || '(tanpa nama)'}" ke ${lain} siswa lain pada kelompok bimbingan Anda?\n\nIsian surat & nilai siswa lain akan diganti dengan isian siswa ini.`)) return;
            const salinan = JSON.parse(JSON.stringify(sumber.daftarSurat));
            barisUjianKenaikan.forEach((row, i) => { if (i !== idx) row.daftarSurat = JSON.parse(JSON.stringify(salinan)); });
            simpanDraftUjianGuru();
            renderTabelUjianKenaikan();
            window.mutqinToast(`📋 Isian diterapkan ke ${lain} siswa lain pada kelompok bimbingan.`);
        }

        // Poin 2: simpan hasil ujian SATU siswa langsung ke database (muncul di Info siswa)
        function simpanSiswaSatuUjian(idx) {
            if (!currentUser || currentUser.role !== 'guru') return alert('Fitur ini untuk Guru Pembimbing.');
            const row = barisUjianKenaikan[idx];
            if (!row) return;
            if (String(row.nama || '').trim() === '') return alert('Isi nama siswa terlebih dahulu.');
            const autoSyahadah = document.getElementById('ujianAutoSyahadah') ? document.getElementById('ujianAutoSyahadah').checked : true;
            if (!confirm(`Simpan hasil ujian "${row.nama}" ke database${autoSyahadah && row.status === 'Naik' ? ' dan perbarui tingkatan syahadahnya' : ''}?`)) return;
            const santri = cariSantriUntukBarisUjian(row);
            const syahadahAwal = santri ? syahadahSiswa(santri) : normalisasiSyahadah(row.syahadah);
            let syahadahBaru = syahadahAwal;
            if (autoSyahadah && santri && row.status === 'Naik') {
                syahadahBaru = row.syahadahTujuan ? normalisasiSyahadah(row.syahadahTujuan) : syahadahBerikutnya(syahadahAwal);
                const idxSantri = dataSantri.findIndex(s => s.id === santri.id);
                if (idxSantri !== -1) dataSantri[idxSantri].syahadah = syahadahBaru;
                dataTasmi.forEach(t => { if (t.santriId === santri.id) t.syahadah = syahadahBaru; });
            }
            dataUjian.unshift({
                id: 'uj_' + Date.now(),
                tanggalSimpan: new Date().toLocaleDateString('id-ID', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }),
                guruId: currentUser.data.id,
                guruNama: currentUser.data.nama,
                halaqah: currentUser.data.halaqah,
                pengampu: document.getElementById('ujianGuruPengampu').value.trim(),
                level: document.getElementById('ujianLevel').value.trim(),
                tempatTanggal: document.getElementById('ujianTempatTanggal').value.trim(),
                penguji: document.getElementById('ujianNamaPenguji').value.trim(),
                tampilRata: opsiRataUjian === true,
                autoSyahadah: autoSyahadah,
                baris: [{
                    santriId: santri ? santri.id : '',
                    nama: row.nama,
                    halaqah: santri ? santri.halaqah : (currentUser.data.halaqah || ''),
                    syahadahAwal: syahadahAwal,
                    syahadahBaru: syahadahBaru,
                    status: row.status || '',
                    daftarSurat: (row.daftarSurat || []).map(x => ({ surat: bersihNomorSurah(x.surat), nilai: x.nilai === undefined ? '' : x.nilai })),
                    rata: hitungRataUjianSiswa(row.daftarSurat)
                }]
            });
            if (santri) row.syahadah = syahadahSiswa(santri);
            simpanUjianBanyak([dataUjian[0]]);
            simpanDraftUjianGuru();
            simpanDraftUjianFirebaseSekarang(); // langsung kirim draft terbaru ke database (tanpa menunggu debounce)
            renderArsipUjian('guru');
            renderTabelUjianKenaikan();
            window.mutqinToast('💾 Hasil ujian siswa ini tersimpan ke database & otomatis tampil di Info siswa.');
        }
        function tampilkanDropdownSurahUjian(inputEl, siswaIdx, suratIdx) {
            const dropdownId = `dropdownSurahUjian_${siswaIdx}_${suratIdx}`;
            const dropdown = document.getElementById(dropdownId);
            if (!dropdown) return;

            const keyword = bersihNomorSurah(inputEl.value).toLowerCase().trim();
            const hasilFilter = keyword === ''
                ? DAFTAR_114_SURAH
                : DAFTAR_114_SURAH.filter(namaSurah => namaSurah.toLowerCase().includes(keyword));

            if (!hasilFilter.length) {
                dropdown.classList.add('hidden');
                return;
            }

            dropdown.innerHTML = hasilFilter.map(namaSurah => `
                <div onmousedown="event.preventDefault(); pilihSurahUjian(${siswaIdx}, ${suratIdx}, this.getAttribute('data-surah'))" ontouchstart="event.preventDefault(); pilihSurahUjian(${siswaIdx}, ${suratIdx}, this.getAttribute('data-surah'))" data-surah="${escapeHtmlMutqin(namaSurah)}" class="px-3 py-2 text-xs hover:bg-emerald-50 hover:text-emerald-800 cursor-pointer border-b border-slate-100 last:border-b-0">${namaSurah}</div>
            `).join('');

            dropdown.classList.remove('hidden');
            posisiDropdownFleksibel(inputEl, dropdown);

            // Sembunyikan dropdown saat klik di luar
            const closeDropdown = (e) => {
                if (!inputEl.contains(e.target) && !dropdown.contains(e.target)) {
                    dropdown.classList.add('hidden');
                    document.removeEventListener('click', closeDropdown);
                    document.removeEventListener('touchstart', closeDropdown);
                }
            };
            setTimeout(() => {
                document.addEventListener('click', closeDropdown);
                document.addEventListener('touchstart', closeDropdown);
            }, 0);
        }

        function pilihSurahUjian(siswaIdx, suratIdx, namaSurah) {
            const nama = bersihNomorSurah(namaSurah);
            updateSuratUjianSiswa(siswaIdx, suratIdx, 'surat', nama);
            // Tulis langsung ke kolom input & tutup dropdown: render lembar sengaja tidak membangun
            // ulang saat fokus masih di dalam form agar pengisian tidak terputus.
            const dropdown = document.getElementById('dropdownSurahUjian_' + siswaIdx + '_' + suratIdx);
            if (dropdown) {
                const input = dropdown.parentElement.querySelector('input');
                if (input) input.value = nama;
                dropdown.classList.add('hidden');
            }
            renderTabelUjianKenaikan();
        }

        // ---- SIMPAN LEMBAR UJIAN KE DATABASE + UPDATE SYAHADAH SISWA ----
        function simpanUjianKeDatabase() {
            if (!currentUser || currentUser.role !== 'guru') return alert('Fitur ini untuk Guru Pembimbing.');
            if (!barisUjianKenaikan.length) return alert('Belum ada baris siswa pada lembar ujian.');

            const barisBernama = barisUjianKenaikan.filter(r => String(r.nama || '').trim() !== '');
            if (!barisBernama.length) return alert('Isi minimal satu nama siswa sebelum menyimpan.');

            const autoSyahadah = document.getElementById('ujianAutoSyahadah') ? document.getElementById('ujianAutoSyahadah').checked : true;
            const pengampu = document.getElementById('ujianGuruPengampu').value.trim();
            const level = document.getElementById('ujianLevel').value.trim();
            const tempatTanggal = document.getElementById('ujianTempatTanggal').value.trim();
            const penguji = document.getElementById('ujianNamaPenguji').value.trim();

            if (!confirm(`Simpan ${barisBernama.length} hasil ujian ke database${autoSyahadah ? ' dan perbarui tingkatan syahadah siswa (Naik = lanjut, Menetap = tetap)' : ''}?`)) return;

            let jumlahNaik = 0, jumlahMenetap = 0;
            const barisArsip = barisBernama.map(row => {
                const santri = cariSantriUntukBarisUjian(row);
                const syahadahAwal = santri ? syahadahSiswa(santri) : normalisasiSyahadah(row.syahadah);
                let syahadahBaru = syahadahAwal;
                if (autoSyahadah && santri) {
                    if (row.status === 'Naik') {
                        // Naik sesuai opsi lompat level jika dipilih, jika tidak otomatis naik 1 level
                        syahadahBaru = row.syahadahTujuan ? normalisasiSyahadah(row.syahadahTujuan) : syahadahBerikutnya(syahadahAwal);
                        jumlahNaik++;
                    }
                    else if (row.status === 'Menetap') { syahadahBaru = syahadahAwal; jumlahMenetap++; }
                    const idxSantri = dataSantri.findIndex(s => s.id === santri.id);
                    if (idxSantri !== -1) dataSantri[idxSantri].syahadah = syahadahBaru;
                    dataTasmi.forEach(t => { if (t.santriId === santri.id) t.syahadah = syahadahBaru; });
                }
                return {
                    santriId: santri ? santri.id : '',
                    nama: row.nama,
                    halaqah: santri ? santri.halaqah : (currentUser.data.halaqah || ''),
                    syahadahAwal: syahadahAwal,
                    syahadahBaru: syahadahBaru,
                    status: row.status || '',
                    daftarSurat: (row.daftarSurat || []).map(x => ({ surat: bersihNomorSurah(x.surat), nilai: x.nilai === undefined ? '' : x.nilai })),
                    rata: hitungRataUjianSiswa(row.daftarSurat)
                };
            });

            dataUjian.unshift({
                id: 'uj_' + Date.now(),
                tanggalSimpan: new Date().toLocaleDateString('id-ID', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }),
                guruId: currentUser.data.id,
                guruNama: currentUser.data.nama,
                halaqah: currentUser.data.halaqah,
                pengampu: pengampu,
                level: level,
                tempatTanggal: tempatTanggal,
                penguji: penguji,
                tampilRata: opsiRataUjian === true,
                autoSyahadah: autoSyahadah,
                baris: barisArsip
            });

            // Sinkronkan syahadah pada draft berjalan
            barisUjianKenaikan.forEach(row => {
                const s = cariSantriUntukBarisUjian(row);
                if (s) row.syahadah = syahadahSiswa(s);
            });

            simpanUjianBanyak([dataUjian[0]]);
            simpanDraftUjianGuru();
            simpanDraftUjianFirebaseSekarang(); // langsung kirim draft terbaru ke database (tanpa menunggu debounce)
            renderTabelUjianKenaikan();
            renderArsipUjian('guru');
            alert(`✅ Hasil ujian tersimpan di database.${autoSyahadah ? `\n${jumlahNaik} siswa naik syahadah, ${jumlahMenetap} siswa menetap.` : ''}`);
        }

        function renderArsipUjian(peran) {
            const wadah = document.getElementById(peran === 'admin' ? 'listArsipUjianAdmin' : 'listArsipUjianGuru');
            if (!wadah) return;
            const kata = (document.getElementById(peran === 'admin' ? 'adminCariArsipUjian' : 'ujianCariArsip')?.value || '').trim().toLowerCase();

            const daftar = dataUjian.filter(l => {
                if (!kata) return true;
                const gabung = [l.level, l.pengampu, l.penguji, l.guruNama, l.tempatTanggal, ...(l.baris || []).map(b => b.nama)].join(' ').toLowerCase();
                return gabung.includes(kata);
            });

            if (!daftar.length) {
                wadah.innerHTML = `<p class="text-xs text-slate-400 italic text-center py-5 bg-slate-50 border border-dashed border-slate-300 rounded-xl">${dataUjian.length ? 'Arsip yang dicari tidak ditemukan.' : 'Belum ada lembar ujian yang disimpan ke database.'}</p>`;
                return;
            }

            wadah.innerHTML = daftar.map(l => {
                const jumlahNaik = (l.baris || []).filter(b => b.status === 'Naik').length;
                const jumlahMenetap = (l.baris || []).filter(b => b.status === 'Menetap').length;
                const barisHtml = (l.baris || []).map((b, i) => {
                    const nilaiRingkas = (b.daftarSurat || []).filter(x => x.nilai !== '' && x.nilai !== undefined).map(x => `${bersihNomorSurah(x.surat) || '-'}: ${x.nilai}`).join(' • ');
                    return `
                        <tr class="border-b border-slate-100">
                            <td class="py-1.5 px-2 text-center text-slate-500">${i + 1}</td>
                            <td class="py-1.5 px-2 font-semibold text-slate-800">${escapeHtmlMutqin(b.nama)}</td>
                            <td class="py-1.5 px-2 whitespace-nowrap">${badgeSyahadahHtml(b.syahadahAwal)} <span class="text-slate-400">→</span> ${badgeSyahadahHtml(b.syahadahBaru || b.syahadahAwal)}</td>
                            <td class="py-1.5 px-2 text-[10px] text-slate-600">${escapeHtmlMutqin(nilaiRingkas || '-')}</td>
                            ${l.tampilRata ? `<td class="py-1.5 px-2 text-center font-bold">${b.rata !== null && b.rata !== undefined ? b.rata : '-'}</td>` : ''}
                            <td class="py-1.5 px-2 text-center"><span class="px-2 py-0.5 rounded-full text-[10px] font-bold ${b.status === 'Naik' ? 'bg-emerald-600 text-white' : b.status === 'Menetap' ? 'bg-amber-500 text-white' : 'bg-slate-200 text-slate-600'}">${escapeHtmlMutqin(b.status || '-')}</span></td>
                            <td class="py-1.5 px-2 text-center">${b.santriId ? `<button onclick="bukaModalInfoSiswa('${b.santriId}')" class="text-emerald-700 font-bold hover:underline text-[11px]">Info</button>` : '<span class="text-slate-300">-</span>'}</td>
                        </tr>
                    `;
                }).join('');
                return `
                    <div class="border border-slate-200 rounded-xl bg-white overflow-hidden kartu-masuk">
                        <div class="bg-slate-50 border-b border-slate-200 p-3 flex flex-col sm:flex-row sm:items-center justify-between gap-2">
                            <div class="min-w-0">
                                <div class="flex flex-wrap items-center gap-2">
                                    <strong class="text-sm text-slate-800">${escapeHtmlMutqin(l.level || 'Ujian Kenaikan')}</strong>
                                    <span class="text-[10px] bg-emerald-100 text-emerald-800 font-bold px-2 py-0.5 rounded-full">${(l.baris || []).length} siswa</span>
                                    <span class="text-[10px] bg-blue-100 text-blue-800 font-bold px-2 py-0.5 rounded-full">Naik ${jumlahNaik}</span>
                                    <span class="text-[10px] bg-amber-100 text-amber-800 font-bold px-2 py-0.5 rounded-full">Menetap ${jumlahMenetap}</span>
                                </div>
                                <p class="text-[11px] text-slate-500 mt-1">📅 ${escapeHtmlMutqin(l.tempatTanggal || l.tanggalSimpan)} • Pengampu: <strong>${escapeHtmlMutqin(l.pengampu || '-')}</strong> • Penguji: <strong>${escapeHtmlMutqin(l.penguji || '-')}</strong> • Disimpan: ${escapeHtmlMutqin(l.tanggalSimpan || '-')}</p>
                            </div>
                            <div class="flex gap-2 flex-shrink-0">
                                <button onclick="cetakArsipUjianPDF('${l.id}')" class="bg-red-600 hover:bg-red-700 text-white font-semibold px-3 py-1.5 rounded-lg text-[11px]">📄 PDF</button>
                                ${peran === 'admin' ? `<button onclick="hapusArsipUjian('${l.id}')" class="bg-rose-50 hover:bg-rose-100 border border-rose-200 text-rose-600 font-bold px-3 py-1.5 rounded-lg text-[11px]">Hapus</button>` : ''}
                            </div>
                        </div>
                        <div class="overflow-x-auto p-2">
                            <table class="w-full text-left text-[11px] border-collapse">
                                <thead>
                                    <tr class="bg-slate-100 text-slate-600">
                                        <th class="py-1.5 px-2 w-8 text-center">No</th>
                                        <th class="py-1.5 px-2">Nama</th>
                                        <th class="py-1.5 px-2">Syahadah</th>
                                        <th class="py-1.5 px-2">Nilai Surat</th>
                                        ${l.tampilRata ? `<th class="py-1.5 px-2 text-center w-16">Rata²</th>` : ''}
                                        <th class="py-1.5 px-2 text-center w-20">Hasil</th>
                                        <th class="py-1.5 px-2 text-center w-14">Aksi</th>
                                    </tr>
                                </thead>
                                <tbody>${barisHtml}</tbody>
                            </table>
                        </div>
                    </div>
                `;
            }).join('');
        }

        function hapusArsipUjian(id) {
            if (!confirm('Hapus arsip lembar ujian ini dari database? Data syahadah siswa tidak dikembalikan otomatis.')) return;
            hapusUjianDb([id]);
        }

        async function exportExcelArsipUjian() {
            await pastikanXlsx();
            if (!dataUjian.length) return alert('Belum ada arsip ujian untuk diexport.');
            const rows = [];
            dataUjian.forEach(l => {
                (l.baris || []).forEach(b => {
                    const nilaiObj = {};
                    (b.daftarSurat || []).forEach((x, i) => { nilaiObj['Surat_' + (i + 1)] = bersihNomorSurah(x.surat); nilaiObj['Nilai_' + (i + 1)] = x.nilai; });
                    rows.push(Object.assign({
                        "Tanggal Ujian": l.tempatTanggal || l.tanggalSimpan,
                        "Level": l.level || '-',
                        "Pengampu": l.pengampu || '-',
                        "Penguji": l.penguji || '-',
                        "Nama Siswa": b.nama,
                        "Halaqah": b.halaqah || '-',
                        "Syahadah Awal": b.syahadahAwal || '-',
                        "Syahadah Baru": b.syahadahBaru || '-',
                        "Hasil": b.status || '-'
                    }, nilaiObj, l.tampilRata ? { "Rata_rata": b.rata } : {}));
                });
            });
            const ws = XLSX.utils.json_to_sheet(rows);
            const wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, ws, "Arsip_Ujian");
            XLSX.writeFile(wb, "Arsip_Ujian_Kenaikan_MUTQIN.xlsx");
        }

        function exportPDFUjianKenaikan() {
            const pengampu = document.getElementById('ujianGuruPengampu').value.trim();
            const level = document.getElementById('ujianLevel').value.trim();
            const tempatTanggal = document.getElementById('ujianTempatTanggal').value.trim() || 'Kotagajah,';
            const penguji = document.getElementById('ujianNamaPenguji').value.trim();

            const rowsToPrint = barisUjianKenaikan.length
                ? barisUjianKenaikan
                : [{ nama: '', daftarSurat: buatDaftarSuratDefaultUjian(11), status: '' }];

            gambarPdfUjian(rowsToPrint, { pengampu, level, tempatTanggal, penguji, tampilRata: opsiRataUjian === true }, { pratinjau: true });
        }

        function cetakArsipUjianPDF(id) {
            const lembar = dataUjian.find(l => l.id === id);
            if (!lembar) return alert('Arsip ujian tidak ditemukan.');
            gambarPdfUjian(lembar.baris || [], {
                pengampu: lembar.pengampu || '',
                level: lembar.level || '',
                tempatTanggal: lembar.tempatTanggal || lembar.tanggalSimpan || '',
                penguji: lembar.penguji || '',
                tampilRata: lembar.tampilRata === true
            }, { pratinjau: true });
        }

        function gambarPdfUjian(rowsToPrint, meta, opsi = {}) {
            const tampilRata = meta.tampilRata === true;
            document.getElementById('pdfUjianPengampuText').innerText = meta.pengampu || '';
            document.getElementById('pdfUjianLevelText').innerText = meta.level || '';
            document.getElementById('pdfUjianTempatTglText').innerText = meta.tempatTanggal || '';
            document.getElementById('pdfUjianTtdPengampu').innerText = meta.pengampu || '( ........................................ )';
            document.getElementById('pdfUjianTtdPenguji').innerText = meta.penguji || '( ........................................ )';

            // Tentukan jumlah kolom surat terbanyak di kelompok ini (minimal 11 kolom ke samping)
            const maxSurat = rowsToPrint.reduce((maks, r) => {
                const len = Array.isArray(r.daftarSurat) ? r.daftarSurat.length : 11;
                return Math.max(maks, len);
            }, 11);

            // Penyesuaian ukuran font & padding otomatis agar 1 kelompok (14-20+ siswa) muat dalam 1 lembar Landscape
            const jumlahSiswa = rowsToPrint.length;
            const fontSize = jumlahSiswa > 16 ? '7pt' : jumlahSiswa > 12 ? '7.5pt' : '8.5pt';
            const cellPad = jumlahSiswa > 16 ? '2px 2px' : jumlahSiswa > 12 ? '3px 3px' : '4px 3px';

            const tabelEl = document.getElementById('tabelPdfUjian');
            if (tabelEl) tabelEl.style.fontSize = fontSize;

            // Header 1 baris: kolom syahadah & baris nama surat teratas dihapus —
            // nama surat kini tampil langsung di sel nilai setiap siswa agar tidak ada kolom yang menggantung.
            document.getElementById('theadPdfUjian').innerHTML = `
                <tr>
                    <th style="border: 1px solid #000; padding: ${cellPad}; width: 24px; text-align: center; background-color: #f8fafc;">NO</th>
                    <th style="border: 1px solid #000; padding: ${cellPad}; width: 15%; text-align: center; background-color: #f8fafc;">NAMA</th>
                    <th colspan="${maxSurat}" style="border: 1px solid #000; padding: ${cellPad}; text-align: center; background-color: #f8fafc;">SURAT &amp; NILAI</th>
                    ${tampilRata ? `<th style="border: 1px solid #000; padding: ${cellPad}; width: 38px; text-align: center; background-color: #f8fafc;">RATA2</th>` : ''}
                    <th style="border: 1px solid #000; padding: ${cellPad}; width: 78px; text-align: center; background-color: #f8fafc;">Naik /<br>Menetap</th>
                </tr>
            `;

            const htmlRows = rowsToPrint.map((r, i) => {
                const listSurat = Array.isArray(r.daftarSurat) ? r.daftarSurat : [];
                const rataNilai = hitungRataUjianSiswa(listSurat);
                const statusTeks = r.status || '&nbsp;';

                let selSuratHtml = '';
                for (let s = 0; s < maxSurat; s++) {
                    const item = listSurat[s] || { surat: '', nilai: '' };
                    const nilaiStr = (item.nilai !== undefined && item.nilai !== '') ? item.nilai : '';
                    const namaSuratBersih = bersihNomorSurah(item.surat);
                    let isiSel = '&nbsp;';
                    if (namaSuratBersih) {
                        isiSel = `<div style="font-size: 6.5pt; line-height: 1.15; word-break: break-word;">${escapeHtmlMutqin(namaSuratBersih)}</div>${nilaiStr !== '' ? `<div style="font-weight: bold; margin-top: 1px;">${nilaiStr}</div>` : ''}`;
                    } else if (nilaiStr !== '') {
                        isiSel = `<strong>${nilaiStr}</strong>`;
                    }
                    selSuratHtml += `<td style="border: 1px solid #000; padding: ${cellPad}; text-align: center; vertical-align: middle;">${isiSel}</td>`;
                }

                return `
                    <tr style="break-inside: avoid; page-break-inside: avoid;">
                        <td style="border: 1px solid #000; padding: ${cellPad}; text-align: center; font-weight: bold;">${i + 1}</td>
                        <td style="border: 1px solid #000; padding: ${cellPad}; font-weight: bold; word-break: break-word;">${escapeHtmlMutqin(r.nama) || '&nbsp;'}</td>
                        ${selSuratHtml}
                        ${tampilRata ? `<td style="border: 1px solid #000; padding: ${cellPad}; text-align: center; font-weight: bold;">${rataNilai !== null ? rataNilai : '&nbsp;'}</td>` : ''}
                        <td style="border: 1px solid #000; padding: ${cellPad}; text-align: center; font-weight: bold;">${statusTeks}</td>
                    </tr>
                `;
            }).join('');

            document.getElementById('tbodyPdfUjian').innerHTML = htmlRows;

            const element = document.getElementById('pdfUjianContainer');
            element.style.display = 'block';
            element.style.width = LEBAR_KANVAS_LANSKAP + 'px'; // identik dengan lebar pratinjau (A4 lanskap)

            if (opsi && opsi.pratinjau) {
                const htmlPratinjau = element.innerHTML;
                element.style.display = 'none';
                element.style.width = '';
                const tinggiAmanLanskap = Math.floor(198 * LEBAR_KANVAS_LANSKAP / 285 * 0.96);
                const jumlahHalaman = hitungHalamanPratinjau(htmlPratinjau, LEBAR_KANVAS_LANSKAP, tinggiAmanLanskap);
                bukaPratinjauSuratUmum({
                    judul: 'Pratinjau Lembar Penilaian Ujian Kenaikan',
                    html: htmlPratinjau,
                    orientasi: 'lanskap',
                    info: `Kertas A4 lanskap • ${jumlahHalaman} halaman • ${jumlahSiswa} siswa • terbagi otomatis di ANTARA baris (baris tidak pernah terpotong).`,
                    unduh: () => gambarPdfUjian(rowsToPrint, meta)
                });
                return;
            }

            const namaFileLevel = (meta.level || 'Halaqah').replace(/[^a-zA-Z0-9]/g, '_');
            kirimPdfGenerik(element, {
                margin: [6, 6, 6, 6],
                jsPDF: { unit: 'mm', format: 'a4', orientation: 'landscape' }
            }, `Penilaian_Ujian_Kenaikan_${namaFileLevel}.pdf`).then(() => {
                element.style.display = 'none';
                element.style.width = '';
            });
        }

        // =========================================================================
        // 8F. MENU TASMI' SEKALI DUDUK (ADMIN & GURU, LINTAS KELOMPOK)
        // =========================================================================
        function sufiksPeran(peran) { return peran === 'admin' ? 'Admin' : 'Guru'; }

        function renderPencarianTasmi(peran) {
            const suf = sufiksPeran(peran);
            const input = document.getElementById('tasmiCariSiswa' + suf);
            const wadah = document.getElementById('hasilCariTasmi' + suf);
            if (!input || !wadah) return;
            const kata = input.value.trim().toLowerCase();

            if (!kata) {
                wadah.innerHTML = `<p class="text-[11px] text-slate-400 italic px-1 py-2">Ketik nama siswa untuk mencari dari seluruh data siswa (${dataSantri.length} siswa terdaftar).</p>`;
                return;
            }

            const hasil = dataSantri.filter(s =>
                (s.nama || '').toLowerCase().includes(kata) ||
                (s.halaqah || '').toLowerCase().includes(kata) ||
                syahadahSiswa(s).toLowerCase().includes(kata)
            ).slice(0, 30);

            if (!hasil.length) {
                wadah.innerHTML = `<p class="text-[11px] text-slate-400 italic px-1 py-2">Siswa tidak ditemukan.</p>`;
                return;
            }

            wadah.innerHTML = hasil.map(s => {
                const sudahAntri = dataTasmi.some(t => t.santriId === s.id && t.status !== 'Selesai');
                return `
                    <div class="flex items-center justify-between gap-2 bg-white border border-slate-200 rounded-xl px-2.5 py-2">
                        <div class="min-w-0">
                            <strong class="block text-xs text-slate-800 truncate">${escapeHtmlMutqin(s.nama)}</strong>
                            <span class="text-[10px] text-slate-500">${escapeHtmlMutqin(s.halaqah)} • ${escapeHtmlMutqin(syahadahSiswa(s))}</span>
                        </div>
                        ${sudahAntri
                            ? `<span class="text-[10px] font-bold text-amber-700 bg-amber-50 border border-amber-200 px-2 py-1 rounded-lg whitespace-nowrap">Sudah antri</span>`
                            : `<button onclick="tambahAntrianTasmi('${s.id}', '${peran}')" class="bg-emerald-600 hover:bg-emerald-700 text-white font-bold px-2.5 py-1.5 rounded-lg text-[11px] whitespace-nowrap">+ Antrian</button>`
                        }
                    </div>
                `;
            }).join('');
        }

        function tambahAntrianTasmi(santriId, peran) {
            const santri = dataSantri.find(s => s.id === santriId);
            if (!santri) return alert('Data siswa tidak ditemukan.');
            if (dataTasmi.some(t => t.santriId === santriId && t.status !== 'Selesai')) {
                return alert('Siswa ini sudah ada dalam antrian tasmi\' yang belum selesai.');
            }
            const suf = sufiksPeran(peran);
            const juzPilihan = document.getElementById('tasmiJuzDefault' + suf)?.value || 'Juz 30';
            const juzCustom = (document.getElementById('tasmiJuzCustom' + suf)?.value || '').trim();
            const pengujiInput = peran === 'admin'
                ? (document.getElementById('tasmiPengujiAdmin')?.value || '').trim()
                : (currentUser && currentUser.role === 'guru' ? currentUser.data.nama : '');

            const nilaiAspek = {};
            ASPEK_TASMI.forEach(a => { nilaiAspek[a.key] = ''; });

            dataTasmi.unshift({
                id: 'tsm_' + Date.now() + '_' + Math.random().toString(36).substr(2, 4),
                santriId: santri.id,
                santriNama: santri.nama,
                halaqah: santri.halaqah,
                syahadah: syahadahSiswa(santri),
                juz: juzCustom || juzPilihan,
                status: 'Antri',
                tanggalDaftar: new Date().toLocaleDateString('id-ID', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }),
                tanggalUji: '',
                penguji: pengujiInput,
                pendaftaranOleh: currentUser ? (currentUser.role === 'admin' ? 'Administrator' : currentUser.data.nama) : '-',
                nilaiAspek: nilaiAspek,
                catatan: ''
            });
            simpanTasmiBaru(dataTasmi[0]);
            renderPencarianTasmi(peran);
            renderTasmi(peran);
            window.mutqinToast(`✅ ${santri.nama} masuk antrian tasmi' ${juzCustom || juzPilihan}.`);
        }

        function hitungNilaiTasmi(item) {
            const nilaiValid = ASPEK_TASMI
                .map(a => (item.nilaiAspek || {})[a.key])
                .filter(v => v !== '' && v !== undefined && v !== null && !isNaN(Number(v)))
                .map(Number);
            if (!nilaiValid.length) return null;
            return Number((nilaiValid.reduce((a, b) => a + b, 0) / nilaiValid.length).toFixed(1));
        }

        function daftarTasmiTerfilter(peran) {
            const suf = sufiksPeran(peran);
            const status = document.getElementById('tasmiFilterStatus' + suf)?.value || 'SEMUA';
            const kata = (document.getElementById('tasmiFilterNama' + suf)?.value || '').trim().toLowerCase();
            return dataTasmi.filter(t => {
                const cocokStatus = status === 'SEMUA' || t.status === status;
                const cocokKata = !kata || [t.santriNama, t.halaqah, t.syahadah, t.juz, t.penguji].join(' ').toLowerCase().includes(kata);
                return cocokStatus && cocokKata;
            });
        }

        // ===== MENU TASMI': DAFTAR NAMA + STATUS DULU -> KLIK -> FORM PENILAIAN =====
        function renderTasmi(peran) {
            const suf = sufiksPeran(peran);
            const wadah = document.getElementById('listTasmi' + suf);
            if (!wadah) return;
            isiPengaturanTasmiUi();

            const statAntri = document.getElementById('tasmiStatAntri' + suf);
            if (statAntri) {
                statAntri.innerText = dataTasmi.filter(t => t.status === 'Antri').length;
                document.getElementById('tasmiStatProses' + suf).innerText = dataTasmi.filter(t => t.status === 'Diuji').length;
                document.getElementById('tasmiStatSelesai' + suf).innerText = dataTasmi.filter(t => t.status === 'Selesai').length;
            }

            // Jangan bangun ulang saat pengguna sedang mengetik pada form (fokus tidak boleh hilang);
            // nilai & catatan sudah disimpan langsung oleh handler input.
            if (wadah.contains(document.activeElement) && document.activeElement.tagName === 'INPUT') return;

            const nav = navigasiDaftar['tasmi' + suf];
            const daftar = daftarTasmiTerfilter(peran);

            // MODE DETAIL: form pengisian lengkap milik satu siswa (semua fitur lama tersedia di sini)
            if (nav.mode === 'detail') {
                const t = dataTasmi.find(item => item.id === nav.id);
                if (t) {
                    const posisi = daftar.findIndex(x => x.id === t.id);
                    wadah.innerHTML = `
                        <button onclick="kembaliDaftarTasmi('${peran}')" class="bg-slate-200 hover:bg-slate-300 text-slate-700 font-bold px-4 py-2.5 rounded-xl text-sm">← Kembali ke Daftar Tasmi'</button>
                        ${htmlKartuTasmi(t, posisi !== -1 ? posisi : 0, peran)}
                    `;
                    updateJumlahTerpilihTasmi();
                    return;
                }
                nav.mode = 'daftar';
                nav.id = null;
            }

            // MODE DAFTAR: nama + status (Antri / Proses / Selesai), klik untuk mengisi nilai
            if (!daftar.length) {
                wadah.innerHTML = `<p class="text-xs text-slate-400 italic text-center py-6 bg-slate-50 border border-dashed border-slate-300 rounded-xl">${dataTasmi.length ? 'Tidak ada antrian yang cocok dengan filter.' : 'Belum ada siswa dalam antrian tasmi\'. Cari nama siswa di atas lalu tekan "+ Antrian".'}</p>`;
                updateJumlahTerpilihTasmi();
                return;
            }

            wadah.innerHTML = `
                <p class="text-[11px] text-slate-500 italic">Ketuk nama siswa untuk membuka form penilaian tasmi'.</p>
                <div class="space-y-2.5">
                ${daftar.map((t, idx) => {
                    const nilaiAkhir = hitungNilaiTasmi(t);
                    const p = nilaiAkhir !== null ? dapatkanPredikat(nilaiAkhir) : null;
                    const warnaStatus = t.status === 'Selesai' ? 'bg-emerald-600 text-white' : t.status === 'Diuji' ? 'bg-blue-600 text-white' : 'bg-amber-500 text-white';
                    const labelStatus = t.status === 'Diuji' ? 'Proses' : t.status;
                    return `
                    <div class="border-2 border-slate-200 hover:border-emerald-400 bg-white rounded-2xl p-3.5 sm:p-4 flex items-center gap-3 shadow-sm transition kartu-masuk">
                        ${peran === 'admin' ? `<input type="checkbox" value="${t.id}" onchange="updateJumlahTerpilihTasmi()" class="chk-tasmi rounded border-slate-300 text-emerald-600 focus:ring-emerald-500 cursor-pointer w-5 h-5 flex-shrink-0">` : ''}
                        <button type="button" onclick="bukaDetailTasmi('${t.id}', '${peran}')" class="flex items-center gap-3 flex-grow min-w-0 text-left">
                            <span class="w-10 h-10 flex-shrink-0 rounded-xl bg-emerald-600 text-white font-black text-sm flex items-center justify-center">${idx + 1}</span>
                            <span class="min-w-0 flex-grow">
                                <span class="block text-base font-black text-slate-800 truncate">${escapeHtmlMutqin(t.santriNama)}</span>
                                <span class="flex flex-wrap items-center gap-1.5 mt-1">
                                    ${badgeSyahadahHtml(t.syahadah)}
                                    <span class="text-xs text-slate-500">${escapeHtmlMutqin(t.halaqah)}</span>
                                    <span class="px-2.5 py-0.5 rounded-full text-[11px] font-bold ${warnaStatus}">${escapeHtmlMutqin(labelStatus)}</span>
                                    <span class="text-[11px] text-slate-500">${escapeHtmlMutqin(t.juz || '-')}</span>
                                </span>
                            </span>
                            <span class="text-right flex-shrink-0">
                                ${p ? `<span class="block text-xs font-bold text-emerald-700">${nilaiAkhir} • ${p.latin}</span>` : `<span class="block text-[11px] text-slate-400 italic">Belum dinilai</span>`}
                                <span class="block text-emerald-600 font-black text-lg leading-none mt-0.5">›</span>
                            </span>
                        </button>
                    </div>`;
                }).join('')}
                </div>
            `;
            updateJumlahTerpilihTasmi();
        }

        function bukaDetailTasmi(id, peran) {
            const suf = sufiksPeran(peran);
            navigasiDaftar['tasmi' + suf].mode = 'detail';
            navigasiDaftar['tasmi' + suf].id = id;
            renderTasmi(peran);
            const wadah = document.getElementById('listTasmi' + suf);
            if (wadah) wadah.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
        }

        function kembaliDaftarTasmi(peran) {
            const suf = sufiksPeran(peran);
            navigasiDaftar['tasmi' + suf].mode = 'daftar';
            navigasiDaftar['tasmi' + suf].id = null;
            renderTasmi(peran);
        }

        // Kartu penilaian lengkap satu siswa tasmi' (semua fitur lama dipertahankan apa adanya)
        function htmlKartuTasmi(t, idx, peran) {
            const nilaiAkhir = hitungNilaiTasmi(t);
            const p = nilaiAkhir !== null ? dapatkanPredikat(nilaiAkhir) : null;
            const warnaStatus = t.status === 'Selesai'
                ? 'bg-emerald-600 text-white'
                : t.status === 'Diuji' ? 'bg-blue-600 text-white' : 'bg-amber-500 text-white';
            const aspekHtml = ASPEK_TASMI.map(a => {
                const v = (t.nilaiAspek || {})[a.key];
                const pv = (v !== '' && v !== undefined && !isNaN(Number(v))) ? dapatkanPredikat(v) : null;
                return `
                        <div class="bg-slate-50 border border-slate-200 rounded-xl p-2">
                            <label class="block text-[10px] font-bold uppercase text-slate-500 mb-1" title="${escapeHtmlMutqin(a.bobot)}">${a.label}</label>
                            <div class="flex items-center gap-1.5">
                                <input type="number" min="0" max="100" inputmode="numeric" value="${v === undefined || v === null ? '' : escapeHtmlMutqin(v)}" oninput="updateNilaiAspekTasmi('${t.id}', '${a.key}', this.value, '${peran}')" placeholder="0-100" class="w-full border border-slate-300 rounded-lg px-2 py-1.5 text-xs text-center font-bold bg-white focus:ring-2 focus:ring-emerald-500 outline-none">
                                <span id="pred_${t.id}_${a.key}" class="text-[10px] font-bold whitespace-nowrap ${pv ? 'text-emerald-700' : 'text-slate-300'}">${pv ? pv.latin : '-'}</span>
                            </div>
                        </div>
                    `;
            }).join('');

            return `
                    <div class="border border-slate-200 rounded-2xl bg-white shadow-sm overflow-hidden kartu-masuk">
                        <div class="bg-slate-50 border-b border-slate-200 p-3 flex flex-col lg:flex-row lg:items-end gap-2.5">
                            <div class="flex items-start gap-2.5 flex-grow min-w-0">
                                ${peran === 'admin' ? `<input type="checkbox" value="${t.id}" onchange="updateJumlahTerpilihTasmi()" class="chk-tasmi mt-1 rounded border-slate-300 text-emerald-600 focus:ring-emerald-500 cursor-pointer">` : ''}
                                <span class="w-8 h-8 flex-shrink-0 rounded-xl bg-emerald-600 text-white font-black text-xs flex items-center justify-center">${idx + 1}</span>
                                <div class="min-w-0">
                                    <strong class="block text-sm text-slate-800 truncate">${escapeHtmlMutqin(t.santriNama)}</strong>
                                    <div class="flex flex-wrap items-center gap-1.5 mt-1">
                                        ${badgeSyahadahHtml(t.syahadah)}
                                        <span class="text-[10px] text-slate-500">${escapeHtmlMutqin(t.halaqah)}</span>
                                        <span class="px-2 py-0.5 rounded-full text-[10px] font-bold ${warnaStatus}">${escapeHtmlMutqin(t.status)}</span>
                                    </div>
                                    <p class="text-[10px] text-slate-400 mt-1">Daftar: ${escapeHtmlMutqin(t.tanggalDaftar || '-')} • Oleh: ${escapeHtmlMutqin(t.pendaftaranOleh || '-')}${t.tanggalUji ? ` • Diuji: ${escapeHtmlMutqin(t.tanggalUji)}` : ''}</p>
                                </div>
                            </div>
                            <div class="grid grid-cols-2 sm:flex sm:items-end gap-2 lg:flex-shrink-0">
                                <div>
                                    <label class="block text-[10px] font-bold uppercase text-slate-500 mb-0.5">Juz Diujikan</label>
                                    <select onchange="updateFieldTasmi('${t.id}', 'juz', this.value, '${peran}')" class="w-full border border-slate-300 rounded-lg px-2 py-2 text-xs bg-white font-bold text-emerald-800">
                                        ${DAFTAR_JUZ_TASMI.map(j => `<option value="${j}" ${t.juz === j ? 'selected' : ''}>${j}</option>`).join('')}
                                        ${DAFTAR_JUZ_TASMI.includes(t.juz) ? '' : `<option value="${escapeHtmlMutqin(t.juz)}" selected>${escapeHtmlMutqin(t.juz)}</option>`}
                                    </select>
                                </div>
                                <div>
                                    <label class="block text-[10px] font-bold uppercase text-slate-500 mb-0.5">Juz Lainnya</label>
                                    <input type="text" value="${escapeHtmlMutqin(t.juzLainnya || '')}" onchange="updateJuzLainnyaTasmi('${t.id}', this.value, '${peran}')" placeholder="Juz 28 / 1-2" class="w-full sm:w-28 border border-slate-300 rounded-lg px-2 py-2 text-xs bg-white">
                                </div>
                                <div>
                                    <label class="block text-[10px] font-bold uppercase text-slate-500 mb-0.5">Penguji</label>
                                    <input type="text" value="${escapeHtmlMutqin(t.penguji || '')}" onchange="updateFieldTasmi('${t.id}', 'penguji', this.value, '${peran}')" placeholder="Nama penguji" class="w-full sm:w-36 border border-slate-300 rounded-lg px-2 py-2 text-xs bg-white">
                                </div>
                                <div>
                                    <label class="block text-[10px] font-bold uppercase text-slate-500 mb-0.5">Status</label>
                                    <select onchange="ubahStatusTasmi('${t.id}', this.value, '${peran}')" class="w-full border border-slate-300 rounded-lg px-2 py-2 text-xs bg-white font-bold">
                                        <option value="Antri" ${t.status === 'Antri' ? 'selected' : ''}>⏳ Antri</option>
                                        <option value="Diuji" ${t.status === 'Diuji' ? 'selected' : ''}>🎧 Sedang Diuji</option>
                                        <option value="Selesai" ${t.status === 'Selesai' ? 'selected' : ''}>✅ Selesai</option>
                                    </select>
                                </div>
                            </div>
                        </div>

                        <div class="p-3 space-y-2.5">
                            <div class="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-5 gap-2">${aspekHtml}</div>
                            <div class="flex flex-col sm:flex-row gap-2 sm:items-center">
                                <div id="hasilTasmi_${t.id}" class="flex-shrink-0">
                                    ${p
                                        ? `<span class="inline-flex items-center gap-2 px-3 py-2 rounded-xl border text-xs font-bold ${p.badge}">
                                                <span>Nilai Akhir: ${nilaiAkhir}</span><span>•</span>
                                                <span class="font-arab text-base leading-none">${p.arab}</span><span>${p.latin}</span>
                                           </span>`
                                        : `<span class="inline-block px-3 py-2 rounded-xl border border-slate-200 bg-slate-50 text-xs font-semibold text-slate-400">Menunggu input nilai aspek...</span>`
                                    }
                                </div>
                                <input type="text" value="${escapeHtmlMutqin(t.catatan || '')}" onchange="updateFieldTasmi('${t.id}', 'catatan', this.value, '${peran}')" placeholder="Catatan penguji (mis. perlu muroja'ah surat tertentu)..." class="flex-grow border border-slate-300 rounded-lg px-2.5 py-2 text-xs bg-white">
                                <div class="flex flex-wrap gap-2 flex-shrink-0">
                                    <button onclick="cetakBeritaAcaraTasmi('${t.id}')" title="Cetak Surat Keterangan Hasil Tasmi' siswa ini" class="bg-red-50 hover:bg-red-100 border border-red-200 text-red-700 font-bold px-3 py-2 rounded-lg text-[11px]">📄 Surat Hasil</button>
                                    <button onclick="ubahNomorSuratTasmi('${t.id}', '${peran}')" title="Ubah nomor surat keterangan (kosongkan = otomatis sesuai kaidah)" class="bg-amber-50 hover:bg-amber-100 border border-amber-200 text-amber-700 font-bold px-3 py-2 rounded-lg text-[10px]">✏️ No: ${escapeHtmlMutqin(nomorSuratTasmi(t))}</button>
                                    <button onclick="bukaModalInfoSiswa('${t.santriId}')" class="bg-white hover:bg-slate-50 border border-slate-300 text-slate-600 font-bold px-3 py-2 rounded-lg text-[11px]">Info</button>
                                    <button onclick="hapusTasmi('${t.id}', '${peran}')" class="bg-rose-50 hover:bg-rose-100 border border-rose-200 text-rose-600 font-bold px-3 py-2 rounded-lg text-[11px]">Hapus</button>
                                </div>
                            </div>
                            ${p ? `<p class="text-[11px] text-slate-600">${p.keterangan}</p>` : ''}
                        </div>
                    </div>
                `;
        }
        function updateNilaiAspekTasmi(id, kunci, nilai, peran) {
            const item = dataTasmi.find(t => t.id === id);
            if (!item) return;
            if (!item.nilaiAspek) item.nilaiAspek = {};
            let angka = nilai === '' ? '' : Number(nilai);
            if (angka !== '' && !isNaN(angka)) angka = Math.min(100, Math.max(0, angka));
            item.nilaiAspek[kunci] = angka === '' || isNaN(angka) ? '' : angka;
            if (item.status === 'Antri' && hitungNilaiTasmi(item) !== null) item.status = 'Diuji';

            const labelPred = document.getElementById(`pred_${id}_${kunci}`);
            if (labelPred) {
                const pv = (angka !== '' && !isNaN(angka)) ? dapatkanPredikat(angka) : null;
                labelPred.innerText = pv ? pv.latin : '-';
                labelPred.className = `text-[10px] font-bold whitespace-nowrap ${pv ? 'text-emerald-700' : 'text-slate-300'}`;
            }
            const kotakHasil = document.getElementById(`hasilTasmi_${id}`);
            const nilaiAkhir = hitungNilaiTasmi(item);
            if (kotakHasil) {
                if (nilaiAkhir !== null) {
                    const p = dapatkanPredikat(nilaiAkhir);
                    kotakHasil.innerHTML = `<span class="inline-flex items-center gap-2 px-3 py-2 rounded-xl border text-xs font-bold ${p.badge}">
                            <span>Nilai Akhir: ${nilaiAkhir}</span><span>•</span>
                            <span class="font-arab text-base leading-none">${p.arab}</span><span>${p.latin}</span>
                        </span>`;
                } else {
                    kotakHasil.innerHTML = `<span class="inline-block px-3 py-2 rounded-xl border border-slate-200 bg-slate-50 text-xs font-semibold text-slate-400">Menunggu input nilai aspek...</span>`;
                }
            }
            simpanKeFirebaseTasmiRingan(id);
        }

        function updateFieldTasmi(id, field, nilai, peran) {
            const item = dataTasmi.find(t => t.id === id);
            if (!item) return;
            item[field] = String(nilai || '').trim();
            updateNode('tasmi/' + id, { [field]: item[field] }).catch(pesanGagalSimpan);
            renderTasmi(peran);
            window.mutqinToast('✅ Data tasmi\' diperbarui.');
        }

        function updateJuzLainnyaTasmi(id, nilai, peran) {
            const item = dataTasmi.find(t => t.id === id);
            if (!item) return;
            const teks = String(nilai || '').trim();
            item.juzLainnya = teks;
            if (teks) item.juz = teks;
            updateNode('tasmi/' + id, { juzLainnya: teks, juz: item.juz }).catch(pesanGagalSimpan);
            renderTasmi(peran);
            window.mutqinToast('✅ Juz tasmi\' diperbarui.');
        }

        function ubahStatusTasmi(id, status, peran) {
            const item = dataTasmi.find(t => t.id === id);
            if (!item) return;
            if (status === 'Selesai' && hitungNilaiTasmi(item) === null) {
                alert('Isi minimal satu nilai aspek sebelum menandai tasmi\' sebagai Selesai.');
                renderTasmi(peran);
                return;
            }
            item.status = status;
            if (status === 'Diuji' && !item.tanggalUji) {
                item.tanggalUji = new Date().toLocaleDateString('id-ID', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' });
            }
            if (status === 'Selesai') {
                item.tanggalUji = item.tanggalUji || new Date().toLocaleDateString('id-ID', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' });
                const santri = dataSantri.find(s => s.id === item.santriId);
                if (santri) { item.syahadah = syahadahSiswa(santri); item.halaqah = santri.halaqah; }
            }
            updateNode('tasmi/' + id, { status: item.status, tanggalUji: item.tanggalUji || '', syahadah: item.syahadah, halaqah: item.halaqah }).catch(pesanGagalSimpan);
            renderTasmi(peran);
            window.mutqinToast('✅ Status tasmi\' menjadi ' + status + '.');
        }

        function hapusTasmi(id, peran) {
            if (!confirm('Hapus data tasmi\' ini dari antrian/arsip?')) return;
            hapusTasmiDb([id]);
            renderTasmi(peran);
            renderPencarianTasmi(peran);
            window.mutqinToast('🗑️ Data tasmi\' dihapus.');
        }

        function toggleSemuaTasmi(source) {
            document.querySelectorAll('.chk-tasmi').forEach(cb => cb.checked = source.checked);
            updateJumlahTerpilihTasmi();
        }

        function updateJumlahTerpilihTasmi() {
            const badge = document.getElementById('jumlahTerpilihTasmi');
            if (badge) badge.innerText = document.querySelectorAll('.chk-tasmi:checked').length;
        }

        function hapusTasmiTerpilih() {
            const ids = Array.from(document.querySelectorAll('.chk-tasmi:checked')).map(cb => cb.value);
            if (!ids.length) return alert('Centang minimal satu data tasmi\' yang ingin dihapus!');
            if (!confirm(`Hapus ${ids.length} data tasmi' terpilih?`)) return;
            hapusTasmiDb(ids);
            renderTasmi('admin');
            renderPencarianTasmi('admin');
            alert(`✅ ${ids.length} data tasmi' berhasil dihapus.`);
        }

        async function exportExcelTasmi() {
            await pastikanXlsx();
            if (!dataTasmi.length) return alert('Belum ada data tasmi\' untuk diexport.');
            const rows = dataTasmi.map((t, i) => {
                const nilaiAkhir = hitungNilaiTasmi(t);
                const p = nilaiAkhir !== null ? dapatkanPredikat(nilaiAkhir) : null;
                const row = {
                    "No": i + 1,
                    "Nama Siswa": t.santriNama,
                    "Halaqah": t.halaqah,
                    "Syahadah": t.syahadah,
                    "Juz": t.juz,
                    "Status": t.status,
                    "Tanggal Daftar": t.tanggalDaftar,
                    "Tanggal Uji": t.tanggalUji || '-',
                    "Penguji": t.penguji || '-'
                };
                ASPEK_TASMI.forEach(a => { row[a.label] = (t.nilaiAspek || {})[a.key] === undefined ? '' : (t.nilaiAspek || {})[a.key]; });
                row["Nilai Akhir"] = nilaiAkhir === null ? '' : nilaiAkhir;
                row["Predikat"] = p ? p.latin : '';
                row["Keterangan"] = p ? p.keterangan : '';
                row["Catatan"] = t.catatan || '-';
                return row;
            });
            const ws = XLSX.utils.json_to_sheet(rows);
            const wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, ws, "Tasmi");
            XLSX.writeFile(wb, "Rekap_Tasmi_MUTQIN.xlsx");
        }

        async function exportPDFTasmi() {
            await pastikanHtml2pdf();
            if (!dataTasmi.length) return alert('Belum ada data tasmi\' untuk dicetak.');
            document.getElementById('pdfTasmiTanggal').innerText = new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });

            document.getElementById('tbodyPdfTasmi').innerHTML = dataTasmi.map((t, i) => {
                const nilaiAkhir = hitungNilaiTasmi(t);
                const p = nilaiAkhir !== null ? dapatkanPredikat(nilaiAkhir) : null;
                return `
                    <tr>
                        <td style="text-align:center;">${i + 1}</td>
                        <td><strong>${escapeHtmlMutqin(t.santriNama)}</strong></td>
                        <td>${escapeHtmlMutqin(t.syahadah || '-')}</td>
                        <td>${escapeHtmlMutqin(t.halaqah || '-')}</td>
                        <td>${escapeHtmlMutqin(t.juz || '-')}</td>
                        <td>${escapeHtmlMutqin(t.tanggalUji || t.tanggalDaftar || '-')}</td>
                        <td>${escapeHtmlMutqin(t.penguji || '-')}</td>
                        <td style="text-align:center;"><strong>${nilaiAkhir === null ? '-' : nilaiAkhir}</strong></td>
                        <td>${p ? `${p.latin}<br><small>${escapeHtmlMutqin(t.status)}</small>` : escapeHtmlMutqin(t.status)}</td>
                    </tr>
                `;
            }).join('');

            document.getElementById('pdfTasmiRincian').innerHTML = `
                <h3 style="font-size: 10pt; margin: 0 0 6px 0; color: #065f46;">Rincian Nilai Aspek &amp; Kriteria Predikat</h3>
                <table class="pdf-table" style="font-size: 8pt;">
                    <thead>
                        <tr>
                            <th>Nama Siswa</th>
                            ${ASPEK_TASMI.map(a => `<th style="text-align:center;">${a.label}</th>`).join('')}
                            <th style="text-align:center;">Nilai Akhir</th>
                            <th>Catatan Penguji</th>
                        </tr>
                    </thead>
                    <tbody>
                        ${dataTasmi.map(t => {
                            const nilaiAkhir = hitungNilaiTasmi(t);
                            return `<tr>
                                <td><strong>${escapeHtmlMutqin(t.santriNama)}</strong></td>
                                ${ASPEK_TASMI.map(a => { const v = (t.nilaiAspek || {})[a.key]; return `<td style="text-align:center;">${v === '' || v === undefined ? '-' : escapeHtmlMutqin(v)}</td>`; }).join('')}
                                <td style="text-align:center;"><strong>${nilaiAkhir === null ? '-' : nilaiAkhir}</strong></td>
                                <td>${escapeHtmlMutqin(t.catatan || '-')}</td>
                            </tr>`;
                        }).join('')}
                    </tbody>
                </table>
                <p style="font-size: 7.5pt; color: #444; margin-top: 8px;">Kriteria: 95–100 Mumtaz (Sangat Istimewa) • 90–94 Jayyid Jiddan (Sangat Baik) • 80–89 Jayyid (Baik) • 75–79 Maqbul (Cukup) • 60–74 Naqis (Perlu Belajar &amp; Mengulang) • &lt;60 Mardud (Perlu Mengulang Kembali).</p>
            `;

            const element = document.getElementById('pdfTasmiContainer');
            element.style.display = 'block';
            html2pdf().set({
                margin: 8,
                filename: 'Berita_Acara_Tasmi_MUTQIN.pdf',
                image: { type: 'jpeg', quality: 0.98 },
                html2canvas: { scale: 2 },
                jsPDF: { unit: 'mm', format: 'a4', orientation: 'landscape' }
            }).from(element).save().then(() => {
                element.style.display = 'none';
            }).catch(() => {
                element.style.display = 'none';
            });
        }

        // ---- BERITA ACARA / BUKTI KELULUSAN TASMI' PER SISWA (PDF FORMAL) ----
        // ====== BUFFER PENGATURAN SURAT: edit nyaman dulu (tidak tersimpan tiap ketikan),
        // baru dipersist lewat tombol "💾 Simpan Perubahan" di menu Surat & Kop ======
        let pengaturanSuratBelumDisimpan = {};
        let konfigKelas6BelumDisimpan = {};

        function tandaiPengaturanSuratBerubah() {
            perbaruiStatusSimpanSurat();
        }

        function perbaruiStatusSimpanSurat() {
            const el = document.getElementById('statusSimpanSurat');
            const kotor = Object.keys(pengaturanSuratBelumDisimpan).length > 0 || Object.keys(konfigKelas6BelumDisimpan).length > 0;
            if (!el) return;
            el.textContent = kotor ? '● Ada perubahan belum disimpan' : '✅ Semua perubahan tersimpan';
            el.className = kotor
                ? 'text-[11px] font-bold px-3 py-1.5 rounded-full bg-amber-50 text-amber-700 border border-amber-300'
                : 'text-[11px] font-bold px-3 py-1.5 rounded-full bg-emerald-50 text-emerald-700 border border-emerald-200';
        }

        function simpanPengaturanSurat() {
            if (!currentUser || currentUser.role !== 'admin') return window.mutqinToast('🔒 Pengaturan Surat & Kop hanya dapat diubah oleh Administrator.');
            simpanPengaturanSuratDb();
            pengaturanSuratBelumDisimpan = {};
            konfigKelas6BelumDisimpan = {};
            perbaruiStatusSimpanSurat();
            window.mutqinToast('✅ Pengaturan surat & kop tersimpan ke database.');
        }

        // Menu "📄 Surat & Kop" satu instansi bersama — dipindahkan ke panel peran yang aktif
        function pindahkanMenuSurat(peran) {
            if (peran === 'Guru') return; // Pengaturan Surat & Kop hanya untuk administrator
            const root = document.getElementById('menuSuratRoot');
            const wadah = document.getElementById('wadahMenuSurat' + peran);
            if (root && wadah && root.parentElement !== wadah) wadah.appendChild(root);
            isiPengaturanTasmiUi();
            isiKonfigKelas6Ui(peran.toLowerCase());
            perbaruiStatusSimpanSurat();
        }

        function pindahKeMenuSurat() {
            if (currentUser && currentUser.role === 'admin') { switchTabAdmin('surat'); return; }
            window.mutqinToast('🔒 Pengaturan Surat & Kop hanya dapat diubah oleh Administrator.');
        }

        function ubahPengaturanTasmi(field, nilai) {
            if (!currentUser || currentUser.role !== 'admin') return; // khusus administrator
            if (field === 'kkm') {
                const angka = parseInt(nilai, 10);
                pengaturanTasmi.kkm = isNaN(angka) ? 75 : Math.min(100, Math.max(0, angka));
            } else if (field === 'tampilkanKop') {
                pengaturanTasmi.tampilkanKop = nilai === true || nilai === 'true';
            } else {
                pengaturanTasmi[field] = String(nilai === undefined || nilai === null ? '' : nilai);
            }
            // Bufffer: belum tersimpan ke database sampai tombol "💾 Simpan Perubahan" ditekan.
            // Disimpan sementara agar tidak tertimpa snapshot real-time yang datang di tengah edit.
            pengaturanSuratBelumDisimpan[field] = pengaturanTasmi[field];
            tandaiPengaturanSuratBerubah();
        }

        function isiPengaturanTasmiUi() {
            ['Admin', 'Guru'].forEach(suf => {
                const pasangan = [
                    ['tasmiCfgLembaga' + suf, pengaturanTasmi.lembaga],
                    ['tasmiCfgAlamat' + suf, pengaturanTasmi.alamat],
                    ['tasmiCfgKoordinator' + suf, pengaturanTasmi.koordinator],
                    ['tasmiCfgTempat' + suf, pengaturanTasmi.tempat],
                    ['tasmiCfgPenguji1' + suf, pengaturanTasmi.penguji1],
                    ['tasmiCfgPenguji2' + suf, pengaturanTasmi.penguji2],
                    ['tasmiCfgPenguji3' + suf, pengaturanTasmi.penguji3],
                    ['tasmiCfgKkm' + suf, pengaturanTasmi.kkm],
                    ['tasmiCfgBidang' + suf, pengaturanTasmi.bidang],
                    ['tasmiCfgKota' + suf, pengaturanTasmi.kota],
                    ['tasmiCfgNomorStatistik' + suf, pengaturanTasmi.nomorStatistik],
                    ['tasmiCfgKontak' + suf, pengaturanTasmi.kontak],
                    ['tasmiCfgJudul' + suf, pengaturanTasmi.judulSurat],
                    ['tasmiCfgPembuka' + suf, pengaturanTasmi.kalimatPembuka],
                    ['tasmiCfgTabel' + suf, pengaturanTasmi.kalimatTabel],
                    ['tasmiCfgKesimpulan' + suf, pengaturanTasmi.kalimatKesimpulan],
                    ['tasmiCfgPenutup' + suf, pengaturanTasmi.kalimatPenutup]
                ];
                pasangan.forEach(([id, nilai]) => {
                    const el = document.getElementById(id);
                    if (el && document.activeElement !== el) el.value = nilai === undefined || nilai === null ? '' : nilai;
                });
                const posisiEl = document.getElementById('tasmiCfgPosisiTtd' + suf);
                if (posisiEl) posisiEl.value = (pengaturanTasmi.posisiTtd || 'kanan');
                // Saklar "Tampilkan Kop Surat"
                const kopEl = document.getElementById('tasmiCfgTampilkanKop' + suf);
                if (kopEl) kopEl.checked = !(pengaturanTasmi.tampilkanKop === false || pengaturanTasmi.tampilkanKop === 'false');
                // Pratinjau tanda tangan scan koordinator
                const imgTtd = document.getElementById('tasmiCfgTtdKoordinator' + suf);
                const kosongTtd = document.getElementById('tasmiCfgTtdKoordinatorKosong' + suf);
                const srcTtd = pengaturanTasmi.ttdKoordinator || '';
                if (imgTtd) {
                    imgTtd.src = srcTtd;
                    imgTtd.classList.toggle('hidden', !srcTtd);
                }
                if (kosongTtd) kosongTtd.classList.toggle('hidden', !!srcTtd);
                // Pratinjau logo kop surat (kiri & kanan)
                ['Kiri', 'Kanan'].forEach(sisi => {
                    const img = document.getElementById('tasmiCfgLogo' + sisi + suf);
                    const kosong = document.getElementById('tasmiCfgLogo' + sisi + 'Kosong' + suf);
                    const src = pengaturanTasmi['logo' + sisi] || '';
                    if (img) {
                        img.src = src;
                        img.classList.toggle('hidden', !src);
                    }
                    if (kosong) kosong.classList.toggle('hidden', !!src);
                });
            });
        }

        // Nomor surat keterangan tasmi': default otomatis mengikuti kaidah penomoran surat Indonesia
        // (nomor urut / kode surat / bulan Romawi / tahun), dapat diubah per siswa (tersimpan di item.nomorSurat).
        function nomorSuratTasmi(item) {
            const custom = String((item || {}).nomorSurat || '').trim();
            if (custom) return custom;
            const romawiBulan = ['I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X', 'XI', 'XII'][new Date().getMonth()];
            const urut = String(dataTasmi.indexOf(item) + 1).padStart(3, '0');
            return `${urut}/SK-TASMI/${romawiBulan}/${new Date().getFullYear()}`;
        }

        function ubahNomorSuratTasmi(id, peran) {
            const item = dataTasmi.find(t => t.id === id);
            if (!item) return alert('Data tasmi\' tidak ditemukan.');
            const sekarang = nomorSuratTasmi(item);
            const baru = prompt(`Nomor surat keterangan untuk ${(item.santriNama || 'siswa')}:\n\nKosongkan untuk kembali ke nomor otomatis sesuai kaidah.`, sekarang);
            if (baru === null) return; // pengguna membatalkan
            const teks = String(baru).trim();
            if (teks) item.nomorSurat = teks; else delete item.nomorSurat;
            updateNode('tasmi/' + id, { nomorSurat: teks || null }).catch(pesanGagalSimpan);
            renderTasmi(peran);
            window.mutqinToast(teks ? `✅ Nomor surat diubah menjadi: ${teks}` : '✅ Nomor surat dikembalikan ke otomatis.');
        }

        // ====== TEKS SURAT KETERANGAN (bebas diubah admin, ada teks bawaan) ======
        const TEKS_SURAT_TASMI_BAWAAN = {
            judulSurat: "SURAT KETERANGAN HASIL TASMI' AL-QUR'AN",
            kalimatPembuka: 'Yang bertanda tangan di bawah ini, Koordinator Bidang Tahfidz {lembaga}, menerangkan bahwa:',
            kalimatTabel: "Adapun hasil penilaian tasmi' siswa tersebut adalah sebagai berikut:",
            kalimatKesimpulan: 'Berdasarkan hasil penilaian di atas dengan nilai akhir {nilai} (predikat {predikat}), siswa dinyatakan {status} pada {juz}.',
            kalimatPenutup: "Demikian surat keterangan hasil tasmi' ini dibuat untuk dipergunakan sebagaimana mestinya."
        };

        function teksSuratTasmi(kunci) {
            const v = String((pengaturanTasmi || {})[kunci] || '').trim();
            return v || TEKS_SURAT_TASMI_BAWAAN[kunci];
        }

        // Buang kata "Juz" di awal nilai (mis. "Juz 30" -> "30") agar kata tidak ganda
        function bersihkanKataJuz(nilai) {
            return String(nilai || '').trim().replace(/^juz\b\s*/i, '').trim();
        }

        function isiPlaceholderTasmi(teks, peta) {
            return String(teks || '').replace(/\{(\w+)\}/g, (m, k) => {
                if (peta[k] === undefined) return m;
                let v = String(peta[k]);
                // Cegah kata dobel: bila teks template sudah diakhiri kata "Juz" (mis. "pada Juz {juz}")
                // dan nilai {juz} juga berawalan "Juz", buang salah satunya -> "pada Juz 30" bukan "Juz Juz 30".
                if (k === 'juz') {
                    const idx = String(teks || '').indexOf('{' + k + '}');
                    const sebelum = idx >= 0 ? String(teks).slice(0, idx).replace(/\s+$/, '') : '';
                    if (/\bjuz$/i.test(sebelum)) {
                        v = v.replace(/(<[^>]*>)*\s*juz\b\s*/i, (m2, tag) => (tag || ''));
                    }
                }
                return v;
            });
        }

        function prosesLogoTasmi(input, kunci) {
            if (!currentUser || currentUser.role !== 'admin') return; // khusus administrator
            const file = input.files && input.files[0];
            if (!file) return;
            if (!/^image\//.test(file.type)) return alert('File harus berupa gambar (PNG/JPG).');
            const pembaca = new FileReader();
            pembaca.onload = (e) => {
                const img = new Image();
                img.onload = () => {
                    const batas = 240; // tinggi maksimum px agar tersimpan ringan namun tetap tajam
                    const skala = Math.min(1, batas / Math.max(img.height, 1));
                    const kanvas = document.createElement('canvas');
                    kanvas.width = Math.max(1, Math.round(img.width * skala));
                    kanvas.height = Math.max(1, Math.round(img.height * skala));
                    kanvas.getContext('2d').drawImage(img, 0, 0, kanvas.width, kanvas.height);
                    pengaturanTasmi[kunci] = kanvas.toDataURL('image/png');
                    pengaturanSuratBelumDisimpan[kunci] = pengaturanTasmi[kunci];
                    input.value = '';
                    isiPengaturanTasmiUi();
                    window.mutqinToast('✅ Logo kop surat diperbarui — jangan lupa tekan "💾 Simpan Perubahan".');
                };
                img.onerror = () => alert('Gambar gagal dibaca. Coba file PNG/JPG lain.');
                img.src = e.target.result;
            };
            pembaca.readAsDataURL(file);
        }

        function hapusLogoTasmi(kunci) {
            if (!currentUser || currentUser.role !== 'admin') return window.mutqinToast('🔒 Pengaturan Surat & Kop hanya dapat diubah oleh Administrator.');
            delete pengaturanTasmi[kunci];
            pengaturanSuratBelumDisimpan[kunci] = undefined;
            isiPengaturanTasmiUi();
            window.mutqinToast('🗑️ Logo kop surat dihapus — jangan lupa tekan "💾 Simpan Perubahan".');
        }

        // Tanda tangan scan koordinator: alur sama dengan logo (ditata ulang ke dataURL PNG ringan);
        // ukuran akhir di surat diatur htmlImgTtdKoordinator agar selalu pas di blok tanda tangan.
        function prosesTtdKoordinator(input) {
            if (!currentUser || currentUser.role !== 'admin') return; // khusus administrator
            const file = input.files && input.files[0];
            if (!file) return;
            if (!/^image\//.test(file.type)) return alert('File harus berupa gambar (PNG/JPG).');
            const pembaca = new FileReader();
            pembaca.onload = (e) => {
                const img = new Image();
                img.onload = () => {
                    const batas = 240; // tinggi maksimum px agar tersimpan ringan namun tetap tajam
                    const skala = Math.min(1, batas / Math.max(img.height, 1));
                    const kanvas = document.createElement('canvas');
                    kanvas.width = Math.max(1, Math.round(img.width * skala));
                    kanvas.height = Math.max(1, Math.round(img.height * skala));
                    kanvas.getContext('2d').drawImage(img, 0, 0, kanvas.width, kanvas.height);
                    pengaturanTasmi.ttdKoordinator = kanvas.toDataURL('image/png');
                    pengaturanSuratBelumDisimpan.ttdKoordinator = pengaturanTasmi.ttdKoordinator;
                    input.value = '';
                    isiPengaturanTasmiUi();
                    window.mutqinToast('✅ Tanda tangan scan koordinator diperbarui — jangan lupa tekan "💾 Simpan Perubahan".');
                };
                img.onerror = () => alert('Gambar gagal dibaca. Coba file PNG/JPG lain.');
                img.src = e.target.result;
            };
            pembaca.readAsDataURL(file);
        }

        function hapusTtdKoordinator() {
            if (!currentUser || currentUser.role !== 'admin') return window.mutqinToast('🔒 Pengaturan Surat & Kop hanya dapat diubah oleh Administrator.');
            delete pengaturanTasmi.ttdKoordinator;
            pengaturanSuratBelumDisimpan.ttdKoordinator = undefined;
            isiPengaturanTasmiUi();
            window.mutqinToast('🗑️ Tanda tangan scan koordinator dihapus — jangan lupa tekan "💾 Simpan Perubahan".');
        }

        function resetTeksSuratTasmi() {
            if (!currentUser || currentUser.role !== 'admin') return window.mutqinToast('🔒 Pengaturan Surat & Kop hanya dapat diubah oleh Administrator.');
            Object.keys(TEKS_SURAT_TASMI_BAWAAN).forEach(k => {
                delete pengaturanTasmi[k];
                pengaturanSuratBelumDisimpan[k] = undefined;
            });
            isiPengaturanTasmiUi();
            window.mutqinToast('↺ Teks surat dikembalikan ke bawaan — jangan lupa tekan "💾 Simpan Perubahan".');
        }

        // (Pengaturan surat kini berupa markup statik di menu "📄 Surat & Kop" — satu instansi dipindah antar panel peran)

        // ====== KOP SURAT (format resmi: logo kiri, baris teks bertingkat di tengah, garis tebal penutup) ======
        // Struktur baris mengikuti kop sekolah/madrasah pada umumnya:
        //   Nama Lembaga (besar) → Bidang/Unit → Kota/Wilayah → Nomor Statistik (NSS/NPSN) → Alamat lengkap → Kontak.
        // Baris yang dikosongkan otomatis dilewati; kop bisa dimatikan lewat opsi "Tampilkan Kop Surat".
        function htmlKopSuratTasmi(cfg) {
            const tampilKop = !(cfg && (cfg.tampilkanKop === false || cfg.tampilkanKop === 'false'));
            if (!tampilKop) return '';
            const barisKop = [
                { teks: (cfg.lembaga || 'MUTQIN').trim(), gaya: 'utama' },
                { teks: (cfg.bidang || '').trim(), gaya: 'sub' },
                { teks: (cfg.kota || '').trim(), gaya: 'sub' },
                { teks: (cfg.nomorStatistik || '').trim(), gaya: 'statistik' },
                { teks: (cfg.alamat || '').trim(), gaya: 'biasa' },
                { teks: (cfg.kontak || '').trim(), gaya: 'biasa' }
            ].filter(b => b.teks);
            const ukuran = { utama: '15pt', sub: '11pt', statistik: '10pt', biasa: '9.5pt' };
            const tengah = barisKop.map(b => `
                <p style="margin: 0; font-size: ${ukuran[b.gaya]}; font-weight: ${b.gaya === 'biasa' ? 'normal' : 'bold'}; text-transform: ${b.gaya === 'biasa' ? 'none' : 'uppercase'}; letter-spacing: ${b.gaya === 'utama' ? '1px' : 'normal'}; line-height: 1.3;">${escapeHtmlMutqin(b.teks)}</p>
            `).join('');
            const logo = (src) => src
                ? `<div style="width: 122px; text-align: center; flex-shrink: 0;"><img src="${src}" alt="Logo" style="max-height: 86px; max-width: 116px; object-fit: contain;"></div>`
                : `<div style="width: 122px; flex-shrink: 0;"></div>`;
            return `
                <div style="width: 100%; display: flex; align-items: center;">
                    ${logo(cfg.logoKiri)}
                    <div style="flex: 1; text-align: center;">${tengah}</div>
                    ${logo(cfg.logoKanan)}
                </div>
                <div style="border-top: 3px solid #000; margin-top: 5px; margin-bottom: 12px;"></div>
            `;
        }

        // Tanda tangan scan Koordinator: digambar otomatis di atas nama koordinator dengan ukuran
        // yang selalu pas di blok tanda tangan (tinggi ±1,6 cm, tidak melebihi lebar blok, tak melar).
        function htmlImgTtdKoordinator(cfg) {
            const src = (cfg && cfg.ttdKoordinator) || '';
            return src ? `<img src="${src}" alt="Tanda tangan koordinator (scan)" style="height: 62px; max-width: 230px; object-fit: contain; display: block; margin: 2px auto 0 auto;">` : '';
        }

        function jarakTtdKoordinator(cfg, jarakBasah) {
            return (cfg && cfg.ttdKoordinator) ? '2px' : jarakBasah;
        }

        // ====== SURAT KETERANGAN HASIL TASMI' (satu sumber untuk pratinjau & PDF, kertas A4 potret) ======
        function bangunHtmlSuratTasmi(item) {
            const cfg = pengaturanTasmi || {};
            const kkm = Number(cfg.kkm) || 75;
            const nilaiAkhir = hitungNilaiTasmi(item);
            const pred = nilaiAkhir !== null ? dapatkanPredikat(nilaiAkhir) : null;
            const lulus = nilaiAkhir !== null && nilaiAkhir >= kkm;
            const tanggalSurat = new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });
            const tanggalUjiTeks = item.tanggalUji || item.tanggalDaftar || '-';
            const namaLembaga = (cfg.lembaga || 'MUTQIN').trim();
            const nomorSurat = nomorSuratTasmi(item);

            // Urutan penguji: kolom "Penguji" pada kartu siswa lebih diutamakan, sisanya dari pengaturan
            const daftarPenguji = [
                { label: 'Penguji I', nama: (item.penguji || cfg.penguji1 || '').trim() },
                { label: 'Penguji II', nama: (cfg.penguji2 || '').trim() },
                { label: 'Penguji III', nama: (cfg.penguji3 || '').trim() }
            ];

            const barisAspek = ASPEK_TASMI.map((a, i) => {
                const v = (item.nilaiAspek || {})[a.key];
                const ada = v !== '' && v !== undefined && v !== null && !isNaN(Number(v));
                const pv = ada ? dapatkanPredikat(Number(v)) : null;
                return `
                    <tr style="page-break-inside: avoid; break-inside: avoid;">
                        <td style="border: 1px solid #000; padding: 4px 7px; text-align: center;">${i + 1}</td>
                        <td style="border: 1px solid #000; padding: 4px 7px;">${escapeHtmlMutqin(a.label)}</td>
                        <td style="border: 1px solid #000; padding: 4px 7px; text-align: center; font-weight: bold;">${ada ? escapeHtmlMutqin(v) : '-'}</td>
                        <td style="border: 1px solid #000; padding: 4px 7px; text-align: center;">${pv ? pv.latin : '-'}</td>
                    </tr>
                `;
            }).join('');

            const identitas = [
                ['Nama Siswa', item.santriNama],
                ['Kelompok Halaqah', item.halaqah || '-'],
                ['Tingkatan Syahadah', item.syahadah || '-'],
                ['Juz yang Diujikan', item.juz || '-'],
                ['Waktu Pelaksanaan', tanggalUjiTeks]
            ];

            const ttdPenguji = daftarPenguji.map(pg => `
                <div style="width: 31.5%; text-align: center;">
                    <p style="margin: 0;">${pg.label},</p>
                    <p style="margin: 40px 0 0 0; font-weight: bold; text-decoration: underline;">${pg.nama ? escapeHtmlMutqin(pg.nama) : '( ........................................ )'}</p>
                </div>
            `).join('');

            const petaKesimpulan = {
                nilai: `<strong>${nilaiAkhir !== null ? nilaiAkhir : '-'}</strong>`,
                predikat: `<strong>${pred ? pred.latin : '-'}</strong>`,
                status: `<strong style="text-transform: uppercase;">${lulus ? "LULUS TASMI'" : "BELUM LULUS TASMI'"}</strong>`,
                juz: nilaiAkhir !== null ? `<strong>Juz ${escapeHtmlMutqin(bersihkanKataJuz(item.juz) || '-')}</strong>` : '(menunggu kelengkapan nilai aspek)'
            };
            const posisiTtd = (cfg.posisiTtd || 'kanan');

            return `
                <div style="padding: 0 16px;">
                    ${htmlKopSuratTasmi(cfg)}

                    <div style="text-align: center; margin-bottom: 10px;">
                        <h3 style="font-size: 12.5pt; font-weight: bold; margin: 0; text-decoration: underline;">${escapeHtmlMutqin(teksSuratTasmi('judulSurat'))}</h3>
                        <p style="font-size: 10pt; margin: 3px 0 0 0;">Nomor: ${escapeHtmlMutqin(nomorSurat)}</p>
                    </div>

                    <p style="font-size: 10.5pt; margin: 0 0 8px 0; text-align: justify; line-height: 1.45;">${isiPlaceholderTasmi(escapeHtmlMutqin(teksSuratTasmi('kalimatPembuka')), { lembaga: escapeHtmlMutqin(namaLembaga) })}</p>

                    <table style="width: 92%; margin: 0 auto 10px auto; border-collapse: collapse; font-size: 10.5pt;">
                        ${identitas.map(([label, nilai]) => `
                            <tr>
                                <td style="padding: 2px 6px; width: 34%;">${label}</td>
                                <td style="padding: 2px 6px; width: 3%;">:</td>
                                <td style="padding: 2px 6px; font-weight: bold;">${escapeHtmlMutqin(nilai)}</td>
                            </tr>
                        `).join('')}
                    </table>

                    <p style="font-size: 10.5pt; margin: 0 0 7px 0;">${escapeHtmlMutqin(teksSuratTasmi('kalimatTabel'))}</p>
                    <table style="width: 100%; border-collapse: collapse; font-size: 10.5pt; margin-bottom: 9px;">
                        <thead>
                            <tr style="background-color: #f1f5f9;">
                                <th style="border: 1px solid #000; padding: 4px 7px; width: 28px; text-align: center;">No</th>
                                <th style="border: 1px solid #000; padding: 4px 7px; text-align: left;">Aspek Penilaian</th>
                                <th style="border: 1px solid #000; padding: 4px 7px; width: 64px; text-align: center;">Nilai</th>
                                <th style="border: 1px solid #000; padding: 4px 7px; width: 84px; text-align: center;">Predikat</th>
                            </tr>
                        </thead>
                        <tbody>
                            ${barisAspek}
                            <tr style="background-color: #f8fafc;">
                                <td colspan="2" style="border: 1px solid #000; padding: 4px 7px; text-align: right; font-weight: bold;">Nilai Akhir (rata-rata)</td>
                                <td style="border: 1px solid #000; padding: 4px 7px; text-align: center; font-weight: bold;">${nilaiAkhir !== null ? nilaiAkhir : '-'}</td>
                                <td style="border: 1px solid #000; padding: 4px 7px; text-align: center; font-weight: bold;">${pred ? pred.latin : '-'}</td>
                            </tr>
                        </tbody>
                    </table>

                    <p style="font-size: 10.5pt; margin: 3px 0 0 0; text-align: justify; line-height: 1.45;">${isiPlaceholderTasmi(escapeHtmlMutqin(teksSuratTasmi('kalimatKesimpulan')), petaKesimpulan)}</p>
                    ${item.catatan ? `<p style="font-size: 9.5pt; margin: 5px 0 0 0; line-height: 1.4;"><em>Catatan penguji: ${escapeHtmlMutqin(item.catatan)}</em></p>` : ''}
                    <p style="font-size: 10pt; margin: 6px 0 0 0; text-align: justify; line-height: 1.45;">${escapeHtmlMutqin(teksSuratTasmi('kalimatPenutup'))}</p>

                    <!-- Blok tanda tangan: baris 3 penguji di atas, tanda tangan Koordinator (dengan
                         tanggal) PALING BAWAH — posisi kanan/kiri/tengah mengikuti pengaturan surat.
                         Jika ruang halaman tidak cukup, seluruh blok diturunkan utuh ke halaman berikutnya. -->
                    <div id="blokTtdTasmi" style="margin-top: 10px;">
                        <div style="width: 100%; display: flex; justify-content: space-between;">
                            ${ttdPenguji}
                        </div>
                        <div style="width: 100%; display: flex; justify-content: ${posisiTtd === 'kiri' ? 'flex-start' : posisiTtd === 'tengah' ? 'center' : 'flex-end'}; margin-top: 14px;">
                            <div style="width: 42%; text-align: center;">
                                <p style="margin: 0;">${escapeHtmlMutqin(cfg.tempat || 'Kotagajah')}, ${tanggalSurat}</p>
                                <p style="margin: 0;">Koordinator Bidang Tahfidz,</p>
                                ${htmlImgTtdKoordinator(cfg)}
                                <p style="margin: ${jarakTtdKoordinator(cfg, '40px')} 0 0 0; font-weight: bold; text-decoration: underline;">${cfg.koordinator ? escapeHtmlMutqin(cfg.koordinator) : '( ........................................ )'}</p>
                            </div>
                        </div>
                    </div>
                </div>
            `;
        }

        // ====== PRATINJAU SEBELUM CETAK (umum: tasmi', laporan kelas 6, ujian kenaikan) ======
        // Pratinjau = halaman A4 asli selebar kanvas efektif html2pdf, diskala mengikuti layar;
        // unduhan PDF memakai konten yang SAMA PERSIS sehingga hasil cetak identik dengan pratinjau.
        const LEBAR_KANVAS_POTRET = 733.7;   // 194mm lebar pakai A4 potret @96dpi
        const LEBAR_KANVAS_LANSKAP = 1077.2; // 285mm lebar pakai A4 lanskap @96dpi
        let pratinjauUnduhAktif = null;
        let urlPdfSuratAktif = null;
        let pratinjauHtmlCetakAktif = null;   // konten ASLI untuk tombol cetak (tanpa penanda visual)
        let pratinjauOrientasiAktif = 'potret';

        // Penanda batas halaman khusus PRATINJAU: pada PDF, class html2pdf__page-break adalah
        // pemisah halaman nyata tanpa tinggi, sehingga isi di antara penanda = isi tiap halaman PDF.
        function tandaiBatasHalamanPratinjau(html) {
            const penanda = [
                '<div style="border-top: 2px dashed #64748b; margin: 22px 0 26px 0; position: relative; overflow: visible;">',
                '<span style="position: absolute; right: 0; top: -10px; background: #f1f5f9; color: #475569; font-size: 9px; padding: 1px 8px; border-radius: 8px; border: 1px solid #cbd5e1;">batas halaman PDF</span>',
                '</div>'
            ].join('');
            return String(html).split('<div class="html2pdf__page-break"></div>').join(penanda);
        }

        // Hitung jumlah halaman PDF secara NYATA: tiap segmen di antara pemisah halaman eksplisit
        // diukur tingginya pada lebar kanvas yang sama; segmen yang melebihi ruang satu halaman
        // dipecah otomatis html2pdf hanya di ANTARA baris (baris tak pernah terpotong).
        function hitungHalamanPratinjau(html, lebarPx, tinggiAmanPx) {
            const wadah = document.createElement('div');
            wadah.style.cssText = 'position:absolute; left:-9999px; top:0; width:' + lebarPx + 'px; background:#fff; color:#000; font-family:"Times New Roman", Times, serif;';
            document.body.appendChild(wadah);
            const segmen = String(html).split('<div class="html2pdf__page-break"></div>');
            let halaman = 0;
            segmen.forEach(seg => {
                wadah.innerHTML = seg;
                halaman += Math.max(1, Math.ceil(wadah.scrollHeight / tinggiAmanPx));
            });
            document.body.removeChild(wadah);
            return halaman;
        }

        function bukaPratinjauSuratUmum(opsi) {
            const { judul, html, orientasi = 'potret', info = '', unduh, htmlCetak = '', tandaiHalaman = false } = opsi;
            pratinjauUnduhAktif = typeof unduh === 'function' ? unduh : null;
            urlPdfSuratAktif = null;
            pratinjauHtmlCetakAktif = String(htmlCetak || html || '');
            pratinjauOrientasiAktif = orientasi;
            const lebar = orientasi === 'lanskap' ? LEBAR_KANVAS_LANSKAP : LEBAR_KANVAS_POTRET;
            document.getElementById('judulPratinjauSurat').textContent = judul || 'Pratinjau Surat';
            const tombolBuka = document.getElementById('btnBukaPdfSurat');
            if (tombolBuka) tombolBuka.classList.add('hidden');
            const hal = document.getElementById('halamanPratinjauSurat');
            hal.style.width = lebar + 'px';
            hal.style.minHeight = orientasi === 'lanskap' ? '748px' : '1046px';
            hal.style.transform = 'none';
            hal.innerHTML = tandaiHalaman ? tandaiBatasHalamanPratinjau(html) : html;
            // Tinggi konten SEBENARNYA (min-height halaman kosmetik tidak boleh ikut terukur)
            const minHeightLama = hal.style.minHeight;
            hal.style.minHeight = '0';
            const tinggiIsi = hal.scrollHeight;
            hal.style.minHeight = minHeightLama;
            document.getElementById('infoPratinjauSurat').textContent = typeof info === 'function' ? info(tinggiIsi) : info;
            document.getElementById('modalPratinjauSurat').classList.remove('hidden');
            document.body.style.overflow = 'hidden';
            requestAnimationFrame(() => skalaPratinjauSuratUmum(lebar));
        }

        function skalaPratinjauSuratUmum(lebarHalaman) {
            const modal = document.getElementById('modalPratinjauSurat');
            const area = document.getElementById('areaPratinjauSurat');
            const wrap = document.getElementById('pembungkusPratinjauSurat');
            const hal = document.getElementById('halamanPratinjauSurat');
            if (!modal || modal.classList.contains('hidden') || !hal || !hal.innerHTML) return;
            const lebar = lebarHalaman || parseFloat(hal.style.width) || LEBAR_KANVAS_POTRET;
            const s = Math.min(1, Math.max(0.2, (area.clientWidth - 24) / lebar));
            hal.style.transform = 'scale(' + s + ')';
            hal.style.transformOrigin = 'top left';
            wrap.style.width = Math.ceil(lebar * s) + 'px';
            wrap.style.height = Math.ceil(hal.scrollHeight * s) + 'px';
        }
        window.addEventListener('resize', () => skalaPratinjauSuratUmum());

        function tutupPratinjauSuratUmum() {
            document.getElementById('modalPratinjauSurat').classList.add('hidden');
            document.body.style.overflow = '';
            pratinjauUnduhAktif = null;
        }

        function unduhPratinjauSuratUmum() {
            if (pratinjauUnduhAktif) pratinjauUnduhAktif();
        }

        function bukaPdfSuratUmum() {
            if (!urlPdfSuratAktif) return;
            const jendela = window.open(urlPdfSuratAktif, '_blank');
            if (!jendela) {
                window.location.href = urlPdfSuratAktif;
            } else {
                window.mutqinToast('📄 PDF dibuka di tab baru — gunakan menu simpan/unduh penampil untuk menyimpannya.');
            }
        }

        // Cetak lewat dialog printer BAWAAN PERANGKAT: konten, lebar kertas, dan pemenggalan halaman
        // dijamin sama dengan pratinjau (margin & orientasi A4 identik dengan pengaturan PDF html2pdf).
        function cetakPratinjauSuratUmum() {
            if (!pratinjauHtmlCetakAktif) return;
            const lanskap = pratinjauOrientasiAktif === 'lanskap';
            const lebar = lanskap ? LEBAR_KANVAS_LANSKAP : LEBAR_KANVAS_POTRET;
            const marginTegak = lanskap ? 6 : 10; // mm — sama dengan margin html2pdf tiap surat
            const marginDatar = lanskap ? 6 : 8;
            const htmlDokumen = [
                '<!DOCTYPE html><html><head><meta charset="utf-8"><title>Cetak Pratinjau</title><style>',
                `@page { size: A4 ${lanskap ? 'landscape' : 'portrait'}; margin: ${marginTegak}mm ${marginDatar}mm; }`,
                'html, body { margin: 0; padding: 0; background: #fff; }',
                `body { width: ${lebar}px; font-family: 'Times New Roman', Times, serif; color: #000; }`,
                '.html2pdf__page-break { page-break-after: always; break-after: page; height: 0; }',
                'tr { page-break-inside: avoid; break-inside: avoid; }',
                '#blokTtdTasmi { page-break-inside: avoid; break-inside: avoid; }',
                '</style></head><' + 'body>' + pratinjauHtmlCetakAktif + '</' + 'body></' + 'html>'
            ].join('');
            const jalankanDialogCetak = (jendela, doc) => {
                const tungguGambar = (coba) => {
                    const belumSelesai = Array.from((doc && doc.images) || []).some(im => !im.complete);
                    if (belumSelesai && coba < 30) { setTimeout(() => tungguGambar(coba + 1), 100); return; }
                    jendela.focus();
                    jendela.print();
                };
                tungguGambar(0);
            };
            const perangkatApple = /iP(hone|ad|od)/.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
            const perambanSafari = /^((?!chrome|android|crios|fxios).)*safari/i.test(navigator.userAgent);
            if (perangkatApple || perambanSafari) {
                // Safari/iOS: cetak lewat tab baru (iframe tersembunyi tidak didukung)
                const jendela = window.open('', '_blank');
                if (!jendela) {
                    window.mutqinToast('⚠️ Izinkan pop-up untuk mencetak, atau gunakan tombol Unduh PDF.');
                    return;
                }
                jendela.document.open(); jendela.document.write(htmlDokumen); jendela.document.close();
                window.mutqinToast('🖨️ Menyiapkan cetak — pilih printer pada dialog/tab yang terbuka.');
                setTimeout(() => jalankanDialogCetak(jendela, jendela.document), 400);
                return;
            }
            // Laptop / Android / Chrome / Firefox: iframe tersembunyi -> dialog printer bawaan perangkat
            const iframe = document.createElement('iframe');
            iframe.setAttribute('aria-hidden', 'true');
            iframe.style.cssText = 'position: fixed; right: 0; bottom: 0; width: 1px; height: 1px; opacity: 0; border: 0;';
            document.body.appendChild(iframe);
            const doc = iframe.contentWindow.document;
            doc.open(); doc.write(htmlDokumen); doc.close();
            window.mutqinToast('🖨️ Membuka dialog printer bawaan perangkat…');
            setTimeout(() => {
                jalankanDialogCetak(iframe.contentWindow, doc);
                setTimeout(() => { if (iframe.parentElement) iframe.parentElement.removeChild(iframe); }, 60000);
            }, 400);
        }

        // Pengirim PDF umum: html2pdf -> bloburl -> coba unduh langsung + tombol "📂 Buka PDF" (cadangan HP)
        async function kirimPdfGenerik(element, opsiTambahan, namaFile) {
            await pastikanHtml2pdf();
            const tombolUnduh = document.getElementById('btnUnduhPdfSurat');
            if (tombolUnduh) tombolUnduh.disabled = true;
            window.mutqinToast('⏳ Membuat PDF ' + namaFile.replace(/\.pdf$/i, '') + ' — mohon tunggu sebentar.');
            // Dua perbaikan agar hasil PDF utuh & identik di laptop, tablet, maupun HP:
            // 1) html2pdf 0.10.1 gagal (hasil kosong) bila halaman sedang TERSCROLL saat capture —
            //    karenanya posisi gulir disimpan, halaman dibawa ke atas, lalu dikembalikan selesai.
            // 2) Overlay html2pdf (position:fixed selebar layar) memotong sisi kiri/kanan kanvas kertas
            //    yang lebih lebar dari layar (mis. A4 lanskap di HP) — bila kanvas melebihi layar dan
            //    konten TIDAK memakai pemisah halaman html2pdf__page-break, overlay dibuat absolut tanpa
            //    clipping; untuk konten dengan pemisah halaman, perilaku bawaan dipertahankan agar
            //    perhitungan pemenggalnya tetap tepat.
            const gulirX = window.scrollX || 0;
            const gulirY = window.scrollY || 0;
            if (window.scrollTo) { window.scrollTo(0, 0); }
            const kanvasLampauiLayar = (element.offsetWidth || 734) + 24 > (window.innerWidth || 375);
            const adaPemisahHalaman = !!element.querySelector('.html2pdf__page-break');
            let cssPdf = document.getElementById('cssOverlayPdfUtuh');
            if (kanvasLampauiLayar && !adaPemisahHalaman) {
                if (!cssPdf) {
                    cssPdf = document.createElement('style');
                    cssPdf.id = 'cssOverlayPdfUtuh';
                    document.head.appendChild(cssPdf);
                }
                cssPdf.textContent = '.html2pdf__overlay { position: absolute !important; left: 0 !important; top: 0 !important; right: auto !important; bottom: auto !important; width: 100% !important; height: auto !important; overflow: visible !important; } .html2pdf__container { left: 0 !important; margin: 0 !important; }';
            } else if (cssPdf) {
                cssPdf.textContent = '';
            }
            const kembalikanGulir = () => { if (window.scrollTo) { window.scrollTo(gulirX, gulirY); } };
            return html2pdf().set(Object.assign({
                image: { type: 'jpeg', quality: 0.98 },
                html2canvas: { scale: 2 },
                jsPDF: { unit: 'mm', format: 'a4', orientation: 'portrait' },
                pagebreak: { mode: ['css', 'legacy'] }
            }, opsiTambahan, { filename: namaFile })).from(element).toPdf().get('pdf').then((pdf) => {
                kembalikanGulir();
                const url = String(pdf.output('bloburl'));
                urlPdfSuratAktif = url;
                const tombolBuka = document.getElementById('btnBukaPdfSurat');
                if (tombolBuka) tombolBuka.classList.remove('hidden');
                try {
                    const tautan = document.createElement('a');
                    tautan.href = url;
                    tautan.download = namaFile;
                    document.body.appendChild(tautan);
                    tautan.click();
                    tautan.remove();
                } catch (e) { /* unduhan langsung gagal — tombol "📂 Buka PDF" tetap tersedia */ }
                window.mutqinToast('✅ PDF siap. Bila unduhan tidak muncul di HP, tekan tombol "📂 Buka PDF" lalu simpan dari penampil.');
            }).catch(() => {
                kembalikanGulir();
                window.mutqinToast('⚠️ Gagal membuat PDF. Coba lagi, atau gunakan browser Chrome/Firefox terbaru.');
            }).then(() => {
                if (tombolUnduh) tombolUnduh.disabled = false;
            });
        }

        // ====== Pratinjau Surat Keterangan Hasil Tasmi' ======
        let idPratinjauTasmiAktif = null;

        function bukaPratinjauTasmi(id) {
            const item = dataTasmi.find(t => t.id === id);
            if (!item) return alert('Data tasmi\' tidak ditemukan.');
            idPratinjauTasmiAktif = id;
            bukaPratinjauSuratUmum({
                judul: "Pratinjau Surat Keterangan Hasil Tasmi'",
                html: bangunHtmlSuratTasmi(item),
                orientasi: 'potret',
                info: (tinggiIsi) => {
                    const tinggiAman = Math.floor(277 * LEBAR_KANVAS_POTRET / 194 * 0.96);
                    return tinggiIsi <= tinggiAman
                        ? 'Kertas A4 potret • muat 1 halaman • semua tanda tangan utuh.'
                        : "Kertas A4 potret • 2 halaman • blok tanda tangan turun utuh ke halaman ke-2.";
                },
                unduh: () => unduhPdfTasmi()
            });
        }

        function unduhPdfTasmi() {
            const item = dataTasmi.find(t => t.id === idPratinjauTasmiAktif);
            if (!item) return alert('Data tasmi\' tidak ditemukan.');
            const element = document.getElementById('pdfBeritaTasmiContainer');
            const isiPdf = document.getElementById('isiBeritaTasmiPdf');
            // Konten pratinjau dan PDF identik: sama-sama selebar kanvas efektif html2pdf (A4)
            isiPdf.innerHTML = document.getElementById('halamanPratinjauSurat').innerHTML;
            element.style.display = 'block';
            element.style.width = LEBAR_KANVAS_POTRET + 'px';
            element.style.padding = '0';
            // Pemisah halaman terukur: bila isi melebihi ruang teraman satu halaman A4 (277mm),
            // blok tanda tangan diturunkan UTUH ke halaman berikutnya (tidak pernah terpotong).
            const tinggiIsi = isiPdf.scrollHeight;
            const tinggiAman = Math.floor(277 * LEBAR_KANVAS_POTRET / 194 * 0.96);
            if (tinggiIsi > tinggiAman) {
                const blokTtd = document.getElementById('blokTtdTasmi');
                if (blokTtd) blokTtd.insertAdjacentHTML('beforebegin', '<div class="html2pdf__page-break"></div>');
            }
            return kirimPdfGenerik(element, {
                margin: [10, 8, 10, 8],
                jsPDF: { unit: 'mm', format: 'a4', orientation: 'portrait' }
            }, `Surat_Keterangan_Hasil_Tasmi_${(item.santriNama || 'Siswa').replace(/[^a-zA-Z0-9]/g, '_')}.pdf`).then(() => {
                element.style.display = 'none';
                element.style.width = '';
                element.style.padding = '0';
            });
        }

        function cetakBeritaAcaraTasmi(id) {
            // Tombol "📄 Surat Hasil" membuka pratinjau surat terlebih dahulu (aman di HP),
            // unduhan PDF dijalankan lewat tombol "⬇️ Unduh PDF (A4)" pada pratinjau.
            bukaPratinjauTasmi(id);
        }

        // =========================================================================
        // 8G. MENU KELAS 6: CAPAIAN HAFALAN JUZ 29 & 30 + LAPORAN PDF
        // =========================================================================
        const JUZ_29_SURAH = DAFTAR_114_SURAH.slice(66, 77); // Al-Mulk s/d Al-Mursalat (surat 67-77)
        const JUZ_30_SURAH = DAFTAR_114_SURAH.slice(77);     // An-Naba' s/d An-Nas (surat 78-114)

        function htmlPanelKelas6(peran) {
            const suf = sufiksPeran(peran);
            return `
                <div class="bg-white p-5 rounded-2xl border border-slate-200 shadow-sm space-y-4">
                    <div class="border-b pb-3">
                        <h3 class="font-bold text-slate-800 text-base">🏫 Laporan Capaian Hafalan Siswa Kelas 6 (Juz 29 &amp; 30)</h3>
                        <p class="text-xs text-slate-500">Setoran / muroja'ah juz 29 &amp; 30 dengan nilai per surat, opsi juz &amp; surat lainnya, lalu cetak PDF laporan formal per siswa atau semua siswa sekaligus.</p>
                    </div>

                    <div>
                        <label class="block text-xs font-bold uppercase tracking-wide text-slate-500 mb-2">Daftar Siswa Kelas 6 — ketuk nama untuk membuka form pengisian nilai</label>
                        <div id="k6DaftarPilih${suf}" class="space-y-2"></div>
                    </div>

                    <div class="grid grid-cols-1 sm:grid-cols-2 gap-2">
                        <button onclick="pratinjauKelas6Satu('${peran}')" class="w-full bg-red-600 hover:bg-red-700 text-white font-bold px-3 py-3 rounded-xl text-sm">📄 PDF Siswa Terpilih</button>
                        <button onclick="pratinjauKelas6Semua('${peran}')" class="w-full bg-slate-700 hover:bg-slate-800 text-white font-bold px-3 py-3 rounded-xl text-sm">⬇️ PDF Semua Siswa Kelas 6</button>
                    </div>

                    <div id="k6NilaiArea${suf}" class="space-y-4"></div>
                </div>

                <div class="bg-white p-5 rounded-2xl border border-slate-200 shadow-sm space-y-3">
                    <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
                        <div>
                            <h3 class="font-bold text-slate-800 text-sm">Kelola Daftar Siswa Kelas 6</h3>
                            <p class="text-xs text-slate-500">Cari dan tambahkan siswa yang termasuk kelas 6. Daftar dipakai bersama oleh admin &amp; guru pembimbing.</p>
                        </div>
                        <input type="text" id="k6CariTambah${suf}" oninput="kelas6RenderHasilCari('${peran}')" placeholder="🔍 Cari nama siswa untuk ditambahkan..." class="border border-slate-300 rounded-lg p-2 text-xs bg-white focus:ring-2 focus:ring-emerald-500 outline-none sm:w-64">
                    </div>
                    <div id="k6HasilCari${suf}" class="space-y-1.5 max-h-48 overflow-y-auto"></div>
                    <div id="k6DaftarSiswa${suf}" class="flex flex-wrap gap-2"></div>
                </div>

                <div class="bg-white p-5 rounded-2xl border border-slate-200 shadow-sm space-y-3" ${peran === 'admin' ? '' : 'style="display: none" title="Khusus administrator"'}>
                    <div>
                        <h3 class="font-bold text-slate-800 text-sm">⚙️ Pengaturan Kop &amp; Tanda Tangan Laporan Kelas 6</h3>
                        <p class="text-xs text-slate-500">Kop surat laporan kelas 6 <strong>disamakan</strong> dengan Surat Keterangan Hasil Tasmi' — diatur lewat menu <strong>📄 Surat &amp; Kop</strong> di ujung tab (identitas, logo kiri-kanan, letak tanda tangan). Kolom di bawah khusus laporan kelas 6.</p>
                    </div>
                    <div class="grid grid-cols-1 sm:grid-cols-2 gap-3">
                        <div>
                            <label class="block text-xs font-semibold text-slate-600 mb-1">Guru Pembimbing Kelas 6</label>
                            <input type="text" id="k6CfgGuruKelas${suf}" oninput="kelas6UbahKonfig('guruKelas', this.value)" placeholder="Kosongkan = otomatis dari halaqah siswa" class="w-full border border-slate-300 rounded-lg p-2 text-xs bg-white">
                        </div>
                        <div class="flex items-end">
                            <button type="button" onclick="pindahKeMenuSurat()" class="w-full sm:w-auto text-xs font-bold text-emerald-700 bg-emerald-50 hover:bg-emerald-100 border border-emerald-200 rounded-lg px-3 py-2">📄 Buka Menu Surat &amp; Kop</button>
                        </div>
                    </div>
                </div>
            `;
        }

        function renderKelas6(peran) {
            const panel = document.getElementById('panel' + (peran === 'admin' ? 'Admin' : 'Guru') + 'Kelas6');
            if (!panel) return;
            if (!panel.dataset.sudahBangun) {
                panel.innerHTML = htmlPanelKelas6(peran);
                panel.dataset.sudahBangun = '1';
            }
            kelas6UpdateSiswaSelect(peran);
            kelas6RenderKelola(peran);
            kelas6RenderNilai(peran);
            isiKonfigKelas6Ui(peran);
        }

        function kelas6SiswaTerpilih(peran) {
            const suf = sufiksPeran(peran);
            const aktif = navigasiDaftar['kelas6' + suf];
            return dataKelas6.siswa.includes(aktif) ? aktif : '';
        }

        // Daftar siswa kelas 6 (pengganti dropdown): nama besar + progres pengisian, klik -> form nilai
        function kelas6UpdateSiswaSelect(peran) {
            const suf = sufiksPeran(peran);
            const wadah = document.getElementById('k6DaftarPilih' + suf);
            if (!wadah) return;
            const aktif = kelas6SiswaTerpilih(peran);
            if (!dataKelas6.siswa.length) {
                wadah.innerHTML = `<p class="text-xs text-slate-400 italic py-5 bg-slate-50 border border-dashed border-slate-300 rounded-xl text-center">Belum ada siswa kelas 6. Tambahkan pada bagian "Kelola Daftar Siswa Kelas 6" di bawah.</p>`;
                return;
            }
            const semuaSurah = JUZ_29_SURAH.concat(JUZ_30_SURAH);
            wadah.innerHTML = dataKelas6.siswa.map(id => {
                const s = dataSantri.find(x => x.id === id);
                const nama = s ? s.nama : `(Siswa tidak ditemukan: ${id})`;
                const halaqah = s ? s.halaqah : '';
                const syahadah = s ? syahadahSiswa(s) : '';
                const n = dataKelas6.nilai[id] || {};
                const terisi = semuaSurah.filter(jz => n[jz] !== '' && n[jz] !== undefined && !isNaN(Number(n[jz]))).length;
                const aktifKelas = id === aktif ? 'border-emerald-500 bg-emerald-50' : 'border-slate-200 bg-white hover:border-emerald-400';
                const awal = (nama || '?').trim().charAt(0).toUpperCase();
                return `
                <button type="button" onclick="kelas6PilihSiswa('${id}', '${peran}')" class="w-full text-left border-2 rounded-2xl p-3.5 flex items-center gap-3 shadow-sm transition kartu-masuk ${aktifKelas}">
                    <span class="w-10 h-10 flex-shrink-0 rounded-xl ${id === aktif ? 'bg-emerald-600 text-white' : 'bg-slate-200 text-slate-700'} font-black text-sm flex items-center justify-center">${escapeHtmlMutqin(awal)}</span>
                    <span class="flex-grow min-w-0">
                        <span class="block text-base font-black text-slate-800 truncate">${escapeHtmlMutqin(nama)}</span>
                        <span class="flex flex-wrap items-center gap-1.5 mt-1">
                            ${syahadah ? badgeSyahadahHtml(syahadah) : ''}
                            <span class="text-xs text-slate-500">${escapeHtmlMutqin(halaqah)}</span>
                        </span>
                    </span>
                    <span class="text-right flex-shrink-0">
                        <span class="block text-[11px] ${terisi ? 'text-emerald-700 font-bold' : 'text-slate-400 italic'}">${terisi ? 'Terisi ' + terisi + '/' + semuaSurah.length : 'Belum dinilai'}</span>
                        <span class="block text-emerald-600 font-black text-lg leading-none mt-0.5">›</span>
                    </span>
                </button>`;
            }).join('');
        }

        function kelas6PilihSiswa(id, peran) {
            const suf = sufiksPeran(peran);
            navigasiDaftar['kelas6' + suf] = id;
            kelas6UpdateSiswaSelect(peran);
            kelas6RenderNilai(peran, true);
            const area = document.getElementById('k6NilaiArea' + suf);
            if (area) area.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
        }

        function kelas6KembaliDaftar(peran) {
            const suf = sufiksPeran(peran);
            navigasiDaftar['kelas6' + suf] = '';
            kelas6UpdateSiswaSelect(peran);
            kelas6RenderNilai(peran, true);
        }

        // Simpan nilai/tambahan HANYA untuk siswa ini (tulis path kecil): dua guru yang menilai
        // siswa berbeda tidak saling menimpa data, dan perubahan tetap tampil real-time di semua akun.
        function simpanKelas6Siswa(santriId) {
            const upd = {};
            if (dataKelas6.nilai[santriId] !== undefined) upd['kelas6/nilai/' + santriId] = dataKelas6.nilai[santriId];
            if (dataKelas6.tambahan[santriId] !== undefined) upd['kelas6/tambahan/' + santriId] = dataKelas6.tambahan[santriId];
            if (Object.keys(upd).length) updateMulti(upd).catch(pesanGagalSimpan);
        }

        function kelas6RenderKelola(peran) {
            const suf = sufiksPeran(peran);
            const wadah = document.getElementById('k6DaftarSiswa' + suf);
            if (!wadah) return;
            wadah.innerHTML = dataKelas6.siswa.length
                ? dataKelas6.siswa.map(id => {
                    const s = dataSantri.find(x => x.id === id);
                    const nama = s ? s.nama : '(id tidak ditemukan)';
                    const halaqah = s ? ` • ${s.halaqah}` : '';
                    return `<span class="inline-flex items-center gap-2 bg-emerald-50 border border-emerald-200 text-emerald-800 font-bold text-xs px-2.5 py-1.5 rounded-xl">${escapeHtmlMutqin(nama)}${escapeHtmlMutqin(halaqah)}<button onclick="kelas6HapusSiswa('${id}', '${peran}')" title="Keluarkan dari kelas 6" class="text-red-500 font-black leading-none">&times;</button></span>`;
                }).join('')
                : `<p class="text-xs text-slate-400 italic">Belum ada siswa pada daftar kelas 6. Gunakan pencarian di atas untuk menambahkan.</p>`;
            kelas6RenderHasilCari(peran);
        }

        function kelas6RenderHasilCari(peran) {
            const suf = sufiksPeran(peran);
            const wadah = document.getElementById('k6HasilCari' + suf);
            const input = document.getElementById('k6CariTambah' + suf);
            if (!wadah || !input) return;
            const kata = input.value.trim().toLowerCase();
            if (!kata) {
                wadah.innerHTML = `<p class="text-[11px] text-slate-400 italic px-1 py-2">Ketik nama siswa untuk mencari dari seluruh data siswa (${dataSantri.length} siswa terdaftar).</p>`;
                return;
            }
            const hasil = dataSantri.filter(s =>
                !dataKelas6.siswa.includes(s.id) &&
                ((s.nama || '').toLowerCase().includes(kata) || (s.halaqah || '').toLowerCase().includes(kata) || syahadahSiswa(s).toLowerCase().includes(kata))
            ).slice(0, 30);
            wadah.innerHTML = hasil.length
                ? hasil.map(s => `
                    <div class="flex items-center justify-between gap-2 bg-white border border-slate-200 rounded-xl px-2.5 py-2">
                        <div class="min-w-0">
                            <strong class="block text-xs text-slate-800 truncate">${escapeHtmlMutqin(s.nama)}</strong>
                            <span class="text-[10px] text-slate-500">${escapeHtmlMutqin(s.halaqah)} • ${escapeHtmlMutqin(syahadahSiswa(s))}</span>
                        </div>
                        <button onclick="kelas6TambahSiswa('${s.id}', '${peran}')" class="bg-emerald-600 hover:bg-emerald-700 text-white font-bold px-2.5 py-1.5 rounded-lg text-[11px] whitespace-nowrap">+ Kelas 6</button>
                    </div>
                `).join('')
                : `<p class="text-[11px] text-slate-400 italic px-1 py-2">Tidak ada siswa baru yang cocok (siswa yang sudah terdaftar tidak ditampilkan).</p>`;
        }

        function kelas6TambahSiswa(santriId, peran) {
            const s = dataSantri.find(x => x.id === santriId);
            if (!s) return alert('Data siswa tidak ditemukan.');
            if (dataKelas6.siswa.includes(santriId)) return;
            dataKelas6.siswa.push(santriId);
            updateNode('kelas6/siswa', dataKelas6.siswa.reduce((o, id) => { o[id] = true; return o; }, {})).catch(pesanGagalSimpan);
            renderKelas6(peran);
            window.mutqinToast(`✅ ${s.nama} ditambahkan ke daftar kelas 6.`);
        }

        function kelas6HapusSiswa(santriId, peran) {
            const s = dataSantri.find(x => x.id === santriId);
            if (!confirm(`Keluarkan ${s ? s.nama : 'siswa ini'} dari daftar kelas 6? (Nilai capaian hafalannya juga dihapus)`)) return;
            dataKelas6.siswa = dataKelas6.siswa.filter(id => id !== santriId);
            delete dataKelas6.nilai[santriId];
            delete dataKelas6.tambahan[santriId];
            updateMulti({ ['kelas6/siswa/' + santriId]: null, ['kelas6/nilai/' + santriId]: null, ['kelas6/tambahan/' + santriId]: null }).catch(pesanGagalSimpan);
            renderKelas6(peran);
            window.mutqinToast('🗑️ Siswa dikeluarkan dari daftar kelas 6.');
        }

        function kelas6NilaiSurat(santriId, namaSurah) {
            return (dataKelas6.nilai[santriId] || {})[namaSurah];
        }

        function kelas6RenderNilai(peran, paksa = false) {
            const suf = sufiksPeran(peran);
            const wadah = document.getElementById('k6NilaiArea' + suf);
            if (!wadah) return;
            // Jangan bangun ulang saat pengguna sedang mengisi nilai di area ini (fokus tidak boleh hilang);
            // predikat & state sudah diperbarui langsung oleh handler input.
            // Tindakan tambah/hapus baris memanggil dengan paksa=true agar hasilnya langsung tampil di layar.
            if (!paksa && wadah.contains(document.activeElement)) return;
            const idSantri = kelas6SiswaTerpilih(peran);
            const s = dataSantri.find(x => x.id === idSantri);

            if (!idSantri || !s) {
                wadah.innerHTML = `<div class="text-center text-xs text-slate-400 italic py-8 bg-slate-50 border border-dashed border-slate-300 rounded-xl">${dataKelas6.siswa.length ? 'Pilih salah satu siswa pada daftar di atas untuk membuka form pengisian nilai.' : 'Belum ada siswa kelas 6. Tambahkan siswa pada bagian "Kelola Daftar Siswa Kelas 6" di bawah.'}</div>`;
                return;
            }

            const tabelJuz = (judul, daftarSurah, kunciJuz) => `
                <div>
                    <h4 class="font-bold text-slate-700 text-sm border-b pb-1.5 mb-2">${judul} <span class="text-[10px] font-semibold text-slate-400">(surat ${escapeHtmlMutqin(daftarSurah[0])} — ${escapeHtmlMutqin(daftarSurah[daftarSurah.length - 1])})</span></h4>
                    <div class="overflow-x-auto">
                        <table class="w-full text-left text-xs border-collapse">
                            <thead>
                                <tr class="bg-emerald-50 text-emerald-900 border-b border-emerald-200">
                                    <th class="p-2 w-10 text-center">No</th>
                                    <th class="p-2">Nama Surat</th>
                                    <th class="p-2 w-24 text-center">Nilai (0-100)</th>
                                    <th class="p-2 w-24 text-center">Predikat</th>
                                </tr>
                            </thead>
                            <tbody class="divide-y divide-slate-100">
                                ${daftarSurah.map((surah, i) => {
                                    const nilai = kelas6NilaiSurat(idSantri, surah);
                                    const ada = nilai !== undefined && nilai !== '' && !isNaN(Number(nilai));
                                    const pv = ada ? dapatkanPredikat(Number(nilai)) : null;
                                    return `
                                        <tr>
                                            <td class="p-2 text-center text-slate-500">${i + 1}</td>
                                            <td class="p-2 font-semibold text-slate-800">${escapeHtmlMutqin(surah)}</td>
                                            <td class="p-2"><input type="number" min="0" max="100" inputmode="numeric" value="${ada ? escapeHtmlMutqin(nilai) : ''}" oninput="kelas6UbahNilai('${idSantri}', '${kunciJuz}', ${i}, this.value, '${peran}')" placeholder="-" class="w-20 border border-slate-300 rounded-lg px-2 py-1.5 text-xs text-center font-bold bg-white focus:ring-2 focus:ring-emerald-500 outline-none"></td>
                                            <td class="p-2 text-center"><span id="k6Pred${suf}_${kunciJuz}_${i}" class="text-[10px] font-bold ${pv ? 'text-emerald-700' : 'text-slate-300'}">${pv ? pv.latin : '-'}</span></td>
                                        </tr>
                                    `;
                                }).join('')}
                            </tbody>
                        </table>
                    </div>
                </div>
            `;

            const daftarTambahan = dataKelas6.tambahan[idSantri] || [];
            const tabelTambahan = `
                <div>
                    <h4 class="font-bold text-slate-700 text-sm border-b pb-1.5 mb-2">📖 Juz &amp; Surat Lainnya (di luar Juz 29-30)</h4>
                    ${daftarTambahan.length ? `
                        <div class="overflow-x-auto">
                            <table class="w-full text-left text-xs border-collapse">
                                <thead>
                                    <tr class="bg-slate-50 text-slate-700 border-b border-slate-200">
                                        <th class="p-2 w-10 text-center">No</th>
                                        <th class="p-2">Juz</th>
                                        <th class="p-2">Nama Surat</th>
                                        <th class="p-2 w-24 text-center">Ayat</th>
                                        <th class="p-2 w-24 text-center">Nilai</th>
                                        <th class="p-2 w-24 text-center">Predikat</th>
                                        <th class="p-2 w-14 text-center">Aksi</th>
                                    </tr>
                                </thead>
                                <tbody class="divide-y divide-slate-100">
                                    ${daftarTambahan.map((b, i) => {
                                        const ada = b.nilai !== '' && b.nilai !== undefined && !isNaN(Number(b.nilai));
                                        const pv = ada ? dapatkanPredikat(Number(b.nilai)) : null;
                                        return `
                                            <tr>
                                                <td class="p-2 text-center text-slate-500">${i + 1}</td>
                                                <td class="p-2 font-semibold">${escapeHtmlMutqin(b.juz || '-')}</td>
                                                <td class="p-2 font-semibold text-slate-800">${escapeHtmlMutqin(b.surah)}</td>
                                                <td class="p-2 text-center">${b.ayatDari || b.ayatSampai ? `${escapeHtmlMutqin(b.ayatDari || '-')}-${escapeHtmlMutqin(b.ayatSampai || '-')}` : '—'}</td>
                                                <td class="p-2"><input type="number" min="0" max="100" inputmode="numeric" value="${ada ? escapeHtmlMutqin(b.nilai) : ''}" oninput="kelas6UbahNilaiTambahan('${idSantri}', '${b.id}', this.value, '${peran}')" placeholder="-" class="w-20 border border-slate-300 rounded-lg px-2 py-1.5 text-xs text-center font-bold bg-white focus:ring-2 focus:ring-emerald-500 outline-none"></td>
                                                <td class="p-2 text-center"><span id="k6Pred${suf}_c_${b.id}" class="text-[10px] font-bold ${pv ? 'text-emerald-700' : 'text-slate-300'}">${pv ? pv.latin : '-'}</span></td>
                                                <td class="p-2 text-center"><button onclick="kelas6HapusBarisLain('${idSantri}', '${b.id}', '${peran}')" class="text-red-500 font-bold hover:underline text-[11px]">Hapus</button></td>
                                            </tr>
                                        `;
                                    }).join('')}
                                </tbody>
                            </table>
                        </div>
                    ` : `<p class="text-[11px] text-slate-400 italic">Belum ada tambahan surat di luar juz 29-30.</p>`}
                    <div class="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-2 bg-slate-50 border border-slate-200 rounded-xl p-3 mt-2">
                        <div>
                            <label class="block text-[10px] font-bold uppercase text-slate-500 mb-1">Juz</label>
                            <input type="text" id="k6JuzLain${suf}" placeholder="Contoh: Juz 28" class="w-full border border-slate-300 rounded-lg px-2 py-1.5 text-xs bg-white">
                        </div>
                        <div class="relative">
                            <label class="block text-[10px] font-bold uppercase text-slate-500 mb-1">Nama Surat</label>
                            <input type="text" id="k6SurahLain${suf}" oninput="tampilkanDropdownSurahKelas6(this, '${peran}')" onfocus="tampilkanDropdownSurahKelas6(this, '${peran}')" placeholder="Ketik / pilih..." autocomplete="off" class="w-full border border-slate-300 rounded-lg px-2 py-1.5 text-xs bg-white">
                            <div id="k6DropdownSurah${suf}" class="absolute left-0 right-0 top-full mt-1 bg-white border border-slate-300 rounded-lg shadow-lg z-30 max-h-48 overflow-y-auto hidden"></div>
                        </div>
                        <div>
                            <label class="block text-[10px] font-bold uppercase text-slate-500 mb-1">Dari Ayat</label>
                            <input type="number" min="1" id="k6AyatDari${suf}" placeholder="1" class="w-full border border-slate-300 rounded-lg px-2 py-1.5 text-xs bg-white">
                        </div>
                        <div>
                            <label class="block text-[10px] font-bold uppercase text-slate-500 mb-1">Sampai Ayat</label>
                            <input type="number" min="1" id="k6AyatSampai${suf}" placeholder="15" class="w-full border border-slate-300 rounded-lg px-2 py-1.5 text-xs bg-white">
                        </div>
                        <div>
                            <label class="block text-[10px] font-bold uppercase text-slate-500 mb-1">Nilai</label>
                            <input type="number" min="0" max="100" id="k6NilaiLain${suf}" placeholder="0-100" class="w-full border border-slate-300 rounded-lg px-2 py-1.5 text-xs bg-white">
                        </div>
                        <div class="flex items-end">
                            <button onclick="kelas6TambahBarisLain('${peran}')" class="w-full bg-emerald-600 hover:bg-emerald-700 text-white font-bold px-2 py-2 rounded-lg text-xs">+ Tambah</button>
                        </div>
                    </div>
                </div>
            `;

            const ringkas = kelas6Ringkasan(idSantri);

            wadah.innerHTML = `
                <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-2 bg-emerald-50 border border-emerald-200 rounded-xl p-3.5">
                    <div class="min-w-0">
                        <h3 class="font-black text-slate-800 text-base truncate">✏️ Form Nilai — ${escapeHtmlMutqin(s.nama)}</h3>
                        <div class="flex items-center gap-2 mt-1 flex-wrap">${badgeSyahadahHtml(syahadahSiswa(s))}<span class="text-xs text-slate-500">${escapeHtmlMutqin(s.halaqah || '-')}</span></div>
                    </div>
                    <button onclick="kelas6KembaliDaftar('${peran}')" class="bg-white border border-slate-300 hover:bg-slate-50 text-slate-700 font-bold px-4 py-2.5 rounded-xl text-xs whitespace-nowrap flex-shrink-0">← Kembali ke Daftar</button>
                </div>
                ${tabelJuz('📗 Juz 29', JUZ_29_SURAH, '29')}
                ${tabelJuz("📗 Juz 30 (Juz 'Amma)", JUZ_30_SURAH, '30')}
                ${tabelTambahan}
                <div class="bg-emerald-50 border border-emerald-200 rounded-xl p-3.5 grid grid-cols-2 sm:grid-cols-4 gap-3 text-center">
                    <div><p class="text-[10px] font-bold uppercase text-emerald-700">Surah Dinilai</p><p class="text-lg font-black text-slate-800">${ringkas.jumlahDinilai} / ${ringkas.totalSurah}</p></div>
                    <div><p class="text-[10px] font-bold uppercase text-emerald-700">Rata-rata Juz 29</p><p class="text-lg font-black text-slate-800">${ringkas.rata29 !== null ? ringkas.rata29 : '-'}</p></div>
                    <div><p class="text-[10px] font-bold uppercase text-emerald-700">Rata-rata Juz 30</p><p class="text-lg font-black text-slate-800">${ringkas.rata30 !== null ? ringkas.rata30 : '-'}</p></div>
                    <div><p class="text-[10px] font-bold uppercase text-emerald-700">Rata-rata Keseluruhan</p><p class="text-lg font-black text-emerald-800">${ringkas.rataTotal !== null ? ringkas.rataTotal + '<br><span class="text-xs font-bold">' + escapeHtmlMutqin(ringkas.predikat) + '</span>' : '-'}</p></div>
                </div>
            `;
        }

        function kelas6UbahNilai(santriId, kunciJuz, idx, nilai, peran) {
            const daftar = kunciJuz === '29' ? JUZ_29_SURAH : JUZ_30_SURAH;
            const surah = daftar[Number(idx)];
            if (!surah) return;
            if (!dataKelas6.nilai[santriId]) dataKelas6.nilai[santriId] = {};
            let angka = nilai === '' ? '' : Math.min(100, Math.max(0, Number(nilai)));
            dataKelas6.nilai[santriId][surah] = angka === '' || isNaN(angka) ? '' : angka;

            const suf = sufiksPeran(peran);
            const span = document.getElementById(`k6Pred${suf}_${kunciJuz}_${idx}`);
            if (span) {
                const pv = angka !== '' && !isNaN(angka) ? dapatkanPredikat(angka) : null;
                span.innerText = pv ? pv.latin : '-';
                span.className = `text-[10px] font-bold ${pv ? 'text-emerald-700' : 'text-slate-300'}`;
            }
            // Simpan langsung per siswa: aman dari tabrakan antar guru (hanya path siswa ini yang ditulis)
            simpanKelas6Siswa(santriId);
        }

        function kelas6UbahNilaiTambahan(santriId, entryId, nilai, peran) {
            const daftar = dataKelas6.tambahan[santriId] || [];
            const item = daftar.find(b => b.id === entryId);
            if (!item) return;
            let angka = nilai === '' ? '' : Math.min(100, Math.max(0, Number(nilai)));
            item.nilai = angka === '' || isNaN(angka) ? '' : angka;

            const suf = sufiksPeran(peran);
            const span = document.getElementById(`k6Pred${suf}_c_${entryId}`);
            if (span) {
                const pv = angka !== '' && !isNaN(angka) ? dapatkanPredikat(angka) : null;
                span.innerText = pv ? pv.latin : '-';
                span.className = `text-[10px] font-bold ${pv ? 'text-emerald-700' : 'text-slate-300'}`;
            }
            simpanKelas6Siswa(santriId);
        }

        function kelas6TambahBarisLain(peran) {
            const suf = sufiksPeran(peran);
            const idSantri = kelas6SiswaTerpilih(peran);
            if (!idSantri) return alert('Pilih siswa kelas 6 terlebih dahulu.');
            const juz = (document.getElementById('k6JuzLain' + suf)?.value || '').trim();
            const surah = bersihNomorSurah(document.getElementById('k6SurahLain' + suf)?.value || '');
            const ayatDari = (document.getElementById('k6AyatDari' + suf)?.value || '').trim();
            const ayatSampai = (document.getElementById('k6AyatSampai' + suf)?.value || '').trim();
            const nilaiRaw = document.getElementById('k6NilaiLain' + suf)?.value || '';
            const nilai = nilaiRaw === '' ? '' : Math.min(100, Math.max(0, Number(nilaiRaw)));

            if (!juz) return alert('Isi juz surat tersebut (contoh: Juz 28).');
            if (!surah) return alert('Ketik lalu pilih nama surat dari daftar yang muncul.');

            if (!dataKelas6.tambahan[idSantri]) dataKelas6.tambahan[idSantri] = [];
            dataKelas6.tambahan[idSantri].push({
                id: 'k6' + Date.now(),
                juz: juz,
                surah: surah,
                ayatDari: ayatDari,
                ayatSampai: ayatSampai,
                nilai: isNaN(nilai) ? '' : nilai
            });
            simpanKelas6Siswa(idSantri);
            kelas6RenderNilai(peran, true); // paksa agar baris baru langsung tampil (fokus masih di tombol Tambah)
            window.mutqinToast(`✅ ${surah} (${juz}) berhasil ditambahkan ke daftar surat lainnya.`);
            // Kolom nama surat, ayat & nilai dikosongkan; kolom juz dipertahankan untuk penambahan berurutan
            ['k6SurahLain' + suf, 'k6AyatDari' + suf, 'k6AyatSampai' + suf, 'k6NilaiLain' + suf].forEach(id => {
                const el = document.getElementById(id);
                if (el) el.value = '';
            });
            const elJuz = document.getElementById('k6JuzLain' + suf);
            if (elJuz) elJuz.value = juz;
        }

        function kelas6HapusBarisLain(santriId, entryId, peran) {
            const item = (dataKelas6.tambahan[santriId] || []).find(b => b.id === entryId);
            if (!item) {
                kelas6RenderNilai(peran, true);
                return alert('Baris surat tidak ditemukan — kemungkinan sudah dihapus sebelumnya.');
            }
            dataKelas6.tambahan[santriId] = dataKelas6.tambahan[santriId].filter(b => b.id !== entryId);
            simpanKelas6Siswa(santriId);
            kelas6RenderNilai(peran, true); // paksa agar baris yang dihapus langsung hilang dari layar
            window.mutqinToast(`🗑️ ${item.surah} (${item.juz || '-'}) berhasil dihapus dari daftar surat lainnya.`);
        }

        function kelas6UbahKonfig(field, nilai) {
            if (!currentUser || currentUser.role !== 'admin') return; // pengaturan kop laporan kelas 6 khusus admin
            dataKelas6.konfig[field] = String(nilai === undefined || nilai === null ? '' : nilai);
            // Buffer menu "📄 Surat & Kop": tersimpan saat tombol "💾 Simpan Perubahan" ditekan
            konfigKelas6BelumDisimpan[field] = dataKelas6.konfig[field];
            tandaiPengaturanSuratBerubah();
        }

        function isiKonfigKelas6Ui(peran) {
            const suf = sufiksPeran(peran);
            [['k6CfgLembaga' + suf, 'lembaga'], ['k6CfgAlamat' + suf, 'alamat'], ['k6CfgTempat' + suf, 'tempat'], ['k6CfgKoordinator' + suf, 'koordinator'], ['k6CfgGuruKelas' + suf, 'guruKelas']].forEach(([id, field]) => {
                const el = document.getElementById(id);
                if (el && document.activeElement !== el) el.value = dataKelas6.konfig[field] || '';
            });
        }

        function tampilkanDropdownSurahKelas6(inputEl, peran) {
            const suf = sufiksPeran(peran);
            const dropdown = document.getElementById('k6DropdownSurah' + suf);
            if (!dropdown) return;
            const keyword = bersihNomorSurah(inputEl.value).toLowerCase().trim();
            const hasilFilter = keyword === ''
                ? DAFTAR_114_SURAH
                : DAFTAR_114_SURAH.filter(namaSurah => namaSurah.toLowerCase().includes(keyword));
            if (!hasilFilter.length) {
                dropdown.classList.add('hidden');
                return;
            }
            dropdown.innerHTML = hasilFilter.map(namaSurah => `
                <div onmousedown="event.preventDefault(); pilihSurahKelas6('${peran}', this.getAttribute('data-surah'))" ontouchstart="event.preventDefault(); pilihSurahKelas6('${peran}', this.getAttribute('data-surah'))" data-surah="${escapeHtmlMutqin(namaSurah)}" class="px-3 py-2 text-xs hover:bg-emerald-50 hover:text-emerald-800 cursor-pointer border-b border-slate-100 last:border-b-0">${namaSurah}</div>
            `).join('');
            dropdown.classList.remove('hidden');
            const closeDropdown = (e) => {
                if (!inputEl.contains(e.target) && !dropdown.contains(e.target)) {
                    dropdown.classList.add('hidden');
                    document.removeEventListener('click', closeDropdown);
                    document.removeEventListener('touchstart', closeDropdown);
                }
            };
            setTimeout(() => {
                document.addEventListener('click', closeDropdown);
                document.addEventListener('touchstart', closeDropdown);
            }, 0);
        }

        function pilihSurahKelas6(peran, namaSurah) {
            const suf = sufiksPeran(peran);
            const input = document.getElementById('k6SurahLain' + suf);
            const dropdown = document.getElementById('k6DropdownSurah' + suf);
            if (input) input.value = bersihNomorSurah(namaSurah);
            if (dropdown) dropdown.classList.add('hidden');
        }

        function kelas6Ringkasan(idSantri) {
            const nilaiMap = dataKelas6.nilai[idSantri] || {};
            const baris29 = JUZ_29_SURAH.map(s => ({ surah: s, nilai: kelas6NomorValid(nilaiMap[s]) }));
            const baris30 = JUZ_30_SURAH.map(s => ({ surah: s, nilai: kelas6NomorValid(nilaiMap[s]) }));
            const barisLain = (dataKelas6.tambahan[idSantri] || []).map(b => ({ surah: b.surah, juz: b.juz, ayatDari: b.ayatDari, ayatSampai: b.ayatSampai, nilai: kelas6NomorValid(b.nilai) }));
            const semua = [...baris29, ...baris30, ...barisLain];
            const rataDari = daftar => {
                const valid = daftar.map(x => x.nilai).filter(v => v !== null);
                return valid.length ? Number((valid.reduce((a, b) => a + b, 0) / valid.length).toFixed(1)) : null;
            };
            const rataTotal = rataDari(semua);
            return {
                baris29: baris29,
                baris30: baris30,
                barisLain: barisLain,
                jumlahDinilai: semua.filter(x => x.nilai !== null).length,
                totalSurah: semua.length,
                rata29: rataDari(baris29),
                rata30: rataDari(baris30),
                rataTotal: rataTotal,
                predikat: rataTotal !== null ? dapatkanPredikat(rataTotal).latin : null
            };
        }

        function kelas6NomorValid(v) {
            return (v !== '' && v !== undefined && v !== null && !isNaN(Number(v))) ? Number(v) : null;
        }

        // Batas baris Juz 30 yang diletakkan di halaman pertama agar kop + identitas + Juz 29
        // dijamin muat dalam satu halaman A4 portrait (sisanya mengalir utuh ke halaman berikutnya, tidak pernah terpotong).
        const BARIS_B_HALAMAN_SATU = 12;

        function kelas6HalamanPdf(idSantri, terakhir = true) {
            const s = dataSantri.find(x => x.id === idSantri);
            if (!s) return '';
            const cfgK6 = dataKelas6.konfig || {};
            // Kop surat DISAMAKAN dengan menu "📄 Surat & Kop" (pengaturan bersama tasmi' & kelas 6).
            // Nilai lama di dataKelas6.konfig tetap dipakai sebagai cadangan bila pengaturan bersama kosong.
            const cfgS = pengaturanTasmi || {};
            const kopCfg = {
                lembaga: (cfgS.lembaga || cfgK6.lembaga || 'MUTQIN').trim(),
                bidang: (cfgS.bidang || '').trim(),
                kota: (cfgS.kota || '').trim(),
                nomorStatistik: (cfgS.nomorStatistik || '').trim(),
                alamat: (cfgS.alamat || cfgK6.alamat || '').trim(),
                kontak: (cfgS.kontak || '').trim(),
                tampilkanKop: cfgS.tampilkanKop,
                ttdKoordinator: cfgS.ttdKoordinator || '',
                logoKiri: cfgS.logoKiri || '',
                logoKanan: cfgS.logoKanan || ''
            };
            const tempatTtd = (cfgS.tempat || cfgK6.tempat || 'Kotagajah').trim();
            const koordinatorTtd = (cfgS.koordinator || cfgK6.koordinator || '').trim();
            const posisiTtd = (cfgS.posisiTtd || 'kanan');
            const guruText = (cfgK6.guruKelas || '').trim() || (dataGuru.filter(g => g.halaqah === s.halaqah).map(g => g.nama).join(', ') || '-');
            const ringkas = kelas6Ringkasan(idSantri);
            const tanggalSurat = new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });

            const tabelNilai = (judul, daftar, denganJuz, mulaiNomor = 1) => `
                <h4 style="font-size: 10.5pt; font-weight: bold; margin: 10px 0 5px 0;">${judul}</h4>
                <table style="width: 100%; border-collapse: collapse; font-size: 9.5pt;">
                    <thead>
                        <tr style="background-color: #f1f5f9;">
                            <th style="border: 1px solid #000; padding: 3.5px 6px; width: 26px; text-align: center;">No</th>
                            ${denganJuz ? '<th style="border: 1px solid #000; padding: 3.5px 6px; width: 52px; text-align: center;">Juz</th>' : ''}
                            <th style="border: 1px solid #000; padding: 3.5px 6px; text-align: left;">Nama Surat</th>
                            <th style="border: 1px solid #000; padding: 3.5px 6px; width: 62px; text-align: center;">Ayat</th>
                            <th style="border: 1px solid #000; padding: 3.5px 6px; width: 52px; text-align: center;">Nilai</th>
                            <th style="border: 1px solid #000; padding: 3.5px 6px; width: 76px; text-align: center;">Predikat</th>
                        </tr>
                    </thead>
                    <tbody>
                        ${daftar.length ? daftar.map((b, i) => {
                            const pv = b.nilai !== null ? dapatkanPredikat(b.nilai) : null;
                            const ayat = b.ayatDari || b.ayatSampai ? `${b.ayatDari || '-'}-${b.ayatSampai || '-'}` : '—';
                            return `
                                <tr style="page-break-inside: avoid; break-inside: avoid;">
                                    <td style="border: 1px solid #000; padding: 3px 6px; text-align: center;">${mulaiNomor + i}</td>
                                    ${denganJuz ? `<td style="border: 1px solid #000; padding: 3px 6px; text-align: center;">${escapeHtmlMutqin(b.juz || '-')}</td>` : ''}
                                    <td style="border: 1px solid #000; padding: 3px 6px; font-weight: 600;">${escapeHtmlMutqin(b.surah)}</td>
                                    <td style="border: 1px solid #000; padding: 3px 6px; text-align: center;">${ayat}</td>
                                    <td style="border: 1px solid #000; padding: 3px 6px; text-align: center; font-weight: bold;">${b.nilai !== null ? b.nilai : '-'}</td>
                                    <td style="border: 1px solid #000; padding: 3px 6px; text-align: center;">${pv ? pv.latin : '-'}</td>
                                </tr>
                            `;
                        }).join('') : `<tr><td colspan="${denganJuz ? 6 : 5}" style="border: 1px solid #000; padding: 6px; text-align: center; font-style: italic; color: #555;">Belum ada data.</td></tr>`}
                    </tbody>
                </table>
            `;

            const kopIdentitas = `
                ${htmlKopSuratTasmi(kopCfg)}

                <div style="text-align: center; margin-bottom: 12px;">
                    <h3 style="font-size: 12.5pt; font-weight: bold; margin: 0; text-decoration: underline;">LAPORAN CAPAIAN HAFALAN AL-QUR'AN</h3>
                    <p style="font-size: 10.5pt; margin: 3px 0 0 0;">Siswa Kelas 6 — Tahun ${new Date().getFullYear()}</p>
                </div>

                <table style="width: 94%; margin: 0 auto 10px auto; border-collapse: collapse; font-size: 10pt;">
                    <tr><td style="padding: 2px 6px; width: 30%;">Nama Siswa</td><td style="padding: 2px 6px; width: 3%;">:</td><td style="padding: 2px 6px; font-weight: bold;">${escapeHtmlMutqin(s.nama)}</td></tr>
                    <tr><td style="padding: 2px 6px;">Kelompok Halaqah</td><td style="padding: 2px 6px;">:</td><td style="padding: 2px 6px; font-weight: bold;">${escapeHtmlMutqin(s.halaqah || '-')}</td></tr>
                    <tr><td style="padding: 2px 6px;">Guru Pembimbing</td><td style="padding: 2px 6px;">:</td><td style="padding: 2px 6px; font-weight: bold;">${escapeHtmlMutqin(guruText)}</td></tr>
                    <tr><td style="padding: 2px 6px;">Tingkatan Syahadah</td><td style="padding: 2px 6px;">:</td><td style="padding: 2px 6px; font-weight: bold;">${escapeHtmlMutqin(syahadahSiswa(s))}</td></tr>
                    <tr><td style="padding: 2px 6px;">Kelas</td><td style="padding: 2px 6px;">:</td><td style="padding: 2px 6px; font-weight: bold;">6 (Enam)</td></tr>
                </table>
            `;

            const blokBawahIsi = `
                <table style="width: 60%; border-collapse: collapse; font-size: 10pt; margin-top: 10px;">
                    <tr style="page-break-inside: avoid; break-inside: avoid;"><td style="border: 1px solid #000; padding: 4px 8px;">Jumlah surah dinilai</td><td style="border: 1px solid #000; padding: 4px 8px; text-align: center; font-weight: bold;">${ringkas.jumlahDinilai} / ${ringkas.totalSurah}</td></tr>
                    <tr style="page-break-inside: avoid; break-inside: avoid;"><td style="border: 1px solid #000; padding: 4px 8px;">Rata-rata Juz 29</td><td style="border: 1px solid #000; padding: 4px 8px; text-align: center; font-weight: bold;">${ringkas.rata29 !== null ? ringkas.rata29 : '-'}</td></tr>
                    <tr style="page-break-inside: avoid; break-inside: avoid;"><td style="border: 1px solid #000; padding: 4px 8px;">Rata-rata Juz 30</td><td style="border: 1px solid #000; padding: 4px 8px; text-align: center; font-weight: bold;">${ringkas.rata30 !== null ? ringkas.rata30 : '-'}</td></tr>
                    <tr style="page-break-inside: avoid; break-inside: avoid;"><td style="border: 1px solid #000; padding: 4px 8px; font-weight: bold;">Rata-rata keseluruhan</td><td style="border: 1px solid #000; padding: 4px 8px; text-align: center; font-weight: bold;">${ringkas.rataTotal !== null ? `${ringkas.rataTotal} (${escapeHtmlMutqin(ringkas.predikat)})` : '-'}</td></tr>
                </table>

                <p style="font-size: 10pt; margin: 12px 0 0 0; text-align: justify; line-height: 1.5;">Demikian laporan capaian hafalan siswa kelas 6 ini kami sampaikan untuk menjadi bahan informasi orang tua/wali serta bahan tindak lanjut pembinaan tahfizh selanjutnya.</p>

                <div style="width: 100%; display: flex; justify-content: ${posisiTtd === 'tengah' ? 'center' : 'space-between'}; margin-top: 14px;">
                    ${posisiTtd === 'kiri' ? `
                    <div style="width: 45%; text-align: center;">
                        <p style="margin: 0;">${escapeHtmlMutqin(tempatTtd)}, ${tanggalSurat}</p>
                        <p style="margin: 0;">Koordinator Bidang Tahfidz,</p>
                        ${htmlImgTtdKoordinator(cfgS)}
                        <p style="margin: ${jarakTtdKoordinator(cfgS, '46px')} 0 0 0; font-weight: bold; text-decoration: underline;">${koordinatorTtd ? escapeHtmlMutqin(koordinatorTtd) : '( ........................................ )'}</p>
                    </div>
                    <div style="width: 45%; text-align: center;">
                        <p style="margin: 0;">Guru Pembimbing,</p>
                        <p style="margin: 46px 0 0 0; font-weight: bold; text-decoration: underline;">${escapeHtmlMutqin(guruText !== '-' ? guruText : '( ........................................ )')}</p>
                    </div>
                    ` : posisiTtd === 'tengah' ? `
                    <div style="width: 60%; text-align: center;">
                        <p style="margin: 0;">${escapeHtmlMutqin(tempatTtd)}, ${tanggalSurat}</p>
                        <p style="margin: 0;">Koordinator Bidang Tahfidz,</p>
                        ${htmlImgTtdKoordinator(cfgS)}
                        <p style="margin: ${jarakTtdKoordinator(cfgS, '46px')} 0 0 0; font-weight: bold; text-decoration: underline;">${koordinatorTtd ? escapeHtmlMutqin(koordinatorTtd) : '( ........................................ )'}</p>
                    </div>
                </div>
                <div style="width: 100%; display: flex; justify-content: center; margin-top: 14px;">
                    <div style="width: 60%; text-align: center;">
                        <p style="margin: 0;">Guru Pembimbing,</p>
                        <p style="margin: 46px 0 0 0; font-weight: bold; text-decoration: underline;">${escapeHtmlMutqin(guruText !== '-' ? guruText : '( ........................................ )')}</p>
                    </div>
                    ` : `
                    <div style="width: 45%; text-align: center;">
                        <p style="margin: 0;">Guru Pembimbing,</p>
                        <p style="margin: 46px 0 0 0; font-weight: bold; text-decoration: underline;">${escapeHtmlMutqin(guruText !== '-' ? guruText : '( ........................................ )')}</p>
                    </div>
                    <div style="width: 45%; text-align: center;">
                        <p style="margin: 0;">${escapeHtmlMutqin(tempatTtd)}, ${tanggalSurat}</p>
                        <p style="margin: 0;">Koordinator Bidang Tahfidz,</p>
                        ${htmlImgTtdKoordinator(cfgS)}
                        <p style="margin: ${jarakTtdKoordinator(cfgS, '46px')} 0 0 0; font-weight: bold; text-decoration: underline;">${koordinatorTtd ? escapeHtmlMutqin(koordinatorTtd) : '( ........................................ )'}</p>
                    </div>
                    `}
                </div>
            `;

            const baris30Hal1 = ringkas.baris30.slice(0, BARIS_B_HALAMAN_SATU);
            const baris30Hal2 = ringkas.baris30.slice(BARIS_B_HALAMAN_SATU);

            // Estimasi tinggi halaman kedua (piksel). Jika sisa Juz 30 + bagian C diperkirakan menyisakan
            // ruang kurang dari ±350px untuk blok rekap+penutup+tanda tangan, blok bawah diberi
            // pemisah halaman eksplisit agar SELALU utuh di halaman berikutnya (tidak pernah terpotong).
            const tinggiEstimasiHalamanDua = 85
                + baris30Hal2.length * 29
                + (ringkas.barisLain.length ? 90 + ringkas.barisLain.length * 29 : 0);
            const pindahBlokBawah = tinggiEstimasiHalamanDua > 900;

            // HALAMAN 1: kop, identitas, Juz 29, dan awal Juz 30 (jumlah baris tetap agar selalu muat)
            const halamanSatu = `
                <div>
                    ${kopIdentitas}
                    ${tabelNilai("A. Muroja'ah / Setoran Juz 29", ringkas.baris29, false)}
                    ${tabelNilai("B. Muroja'ah / Setoran Juz 30 (Juz 'Amma)", baris30Hal1, false)}
                </div>
                <div class="html2pdf__page-break"></div>
            `;

            // HALAMAN 2 dst: sisa Juz 30 + juz/surat lainnya, lalu rekap, penutup & tanda tangan
            // (blok bawah diturunkan utuh ke halaman berikutnya bila ruang tidak cukup).
            const isiHalamanDua = `
                <div>
                    ${baris30Hal2.length ? tabelNilai("B. Muroja'ah / Setoran Juz 30 (Juz 'Amma) — lanjutan", baris30Hal2, false, BARIS_B_HALAMAN_SATU + 1) : ''}
                    ${ringkas.barisLain.length ? tabelNilai('C. Juz &amp; Surat Lainnya (di luar Juz 29-30)', ringkas.barisLain, true) : ''}
                    ${pindahBlokBawah ? '' : blokBawahIsi}
                </div>
                ${pindahBlokBawah ? `<div class="html2pdf__page-break"></div><div>${blokBawahIsi}</div>` : ''}
                ${terakhir ? '' : '<div class="html2pdf__page-break"></div>'}
            `;

            return halamanSatu + isiHalamanDua;
        }

        function kelas6JalankanPdf(htmlHalaman, namaFile) {
            document.getElementById('isiKelas6Pdf').innerHTML = htmlHalaman;
            const element = document.getElementById('pdfKelas6Container');
            element.style.display = 'block';
            element.style.width = LEBAR_KANVAS_POTRET + 'px'; // identik dengan lebar pratinjau (A4 potret)
            return kirimPdfGenerik(element, {
                margin: [10, 8, 10, 8],
                jsPDF: { unit: 'mm', format: 'a4', orientation: 'portrait' }
            }, namaFile).then(() => {
                element.style.display = 'none';
                element.style.width = '';
            });
        }

        // Pratinjau Laporan Capaian Hafalan Kelas 6 (satu siswa) — isi sama persis dengan PDF
        function pratinjauKelas6Satu(peran) {
            const idSantri = kelas6SiswaTerpilih(peran);
            const s = dataSantri.find(x => x.id === idSantri);
            if (!s) return alert('Pilih siswa kelas 6 terlebih dahulu (tambahkan di bagian kelola daftar jika belum ada).');
            const html = kelas6HalamanPdf(idSantri, true);
            const jumlahHalaman = hitungHalamanPratinjau(html, LEBAR_KANVAS_POTRET, Math.floor(277 * LEBAR_KANVAS_POTRET / 194 * 0.96));
            bukaPratinjauSuratUmum({
                judul: 'Pratinjau Laporan Capaian Hafalan — ' + (s.nama || 'Siswa'),
                html: html,
                tandaiHalaman: true,
                orientasi: 'potret',
                info: `Kertas A4 potret • ${jumlahHalaman} halaman • garis putus-putus = batas halaman yang dijamin; sisanya terbagi otomatis di antara baris (baris utuh).`,
                unduh: () => kelas6JalankanPdf(html, `Laporan_Capaian_Hafalan_Kelas6_${(s.nama || 'Siswa').replace(/[^a-zA-Z0-9]/g, '_')}.pdf`)
            });
        }

        // Pratinjau untuk SELURUH siswa kelas 6 (multi-halaman)
        function pratinjauKelas6Semua(peran) {
            if (!dataKelas6.siswa.length) return alert('Belum ada siswa pada daftar kelas 6.');
            const ids = dataKelas6.siswa.slice();
            const halaman = ids.map((id, i) => kelas6HalamanPdf(id, i === ids.length - 1)).filter(Boolean);
            if (!halaman.length) return alert('Data siswa kelas 6 tidak ditemukan.');
            const html = halaman.join('');
            const jumlahHalaman = hitungHalamanPratinjau(html, LEBAR_KANVAS_POTRET, Math.floor(277 * LEBAR_KANVAS_POTRET / 194 * 0.96));
            bukaPratinjauSuratUmum({
                judul: `Pratinjau Laporan Kelas 6 — ${halaman.length} siswa`,
                html: html,
                tandaiHalaman: true,
                orientasi: 'potret',
                info: `Kertas A4 potret • ${jumlahHalaman} halaman • garis putus-putus = batas halaman yang dijamin; sisanya terbagi otomatis di antara baris (baris utuh).`,
                unduh: () => kelas6JalankanPdf(html, 'Laporan_Capaian_Hafalan_Kelas6_MUTQIN.pdf')
            });
        }

        // =========================================================================
        // 9. EXPORT LAPORAN KE EXCEL & PDF
        // =========================================================================
        async function exportExcel(role) {
            await pastikanXlsx();
            const sumberData = (role === 'guru' && currentUser.data)
                ? dataSetoran.filter(st => st.halaqah === currentUser.data.halaqah)
                : dataSetoran;

            const rows = sumberData.map((st, i) => ({
                "No": i + 1,
                "Tanggal": st.tanggal,
                "Halaqah": st.halaqah,
                "Nama Siswa": st.santriNama,
                "Guru Pembimbing": st.guruNama,
                "Jenis Setoran": st.jenis,
                "Surah": bersihNomorSurah(st.surah),
                "Dari Ayat": st.ayatDari,
                "Sampai Ayat": st.ayatSampai,
                "Nilai": st.nilai,
                "Predikat": st.predikat,
                "Catatan Guru": st.catatan || '-',
                "Validasi Orang Tua": st.validasi_ortu ? 'Sudah Divalidasi' : 'Menunggu Validasi'
            }));

            const ws = XLSX.utils.json_to_sheet(rows);
            const wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, ws, "Rekap_Tahfidz");
            XLSX.writeFile(wb, `Rekap_Tahfidz_MUTQIN.xlsx`);
        }

        async function exportPDF() {
            await pastikanHtml2pdf();
            const filterVal = document.getElementById('adminFilterHalaqah').value;
            const filtered = filterVal === 'SEMUA' ? dataSetoran : dataSetoran.filter(st => st.halaqah === filterVal);

            document.getElementById('pdfFilterHalaqah').innerText = filterVal === 'SEMUA' ? 'Semua Halaqah' : filterVal;
            document.getElementById('pdfTanggalCetak').innerText = new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });

            const tbodyPdf = document.getElementById('tbodyPdfRekap');
            tbodyPdf.innerHTML = filtered.length
                ? filtered.map((st, i) => `
                    <tr>
                        <td style="text-align: center;">${i + 1}</td>
                        <td>${st.tanggal}</td>
                        <td><strong>${escapeHtmlMutqin(st.santriNama)}</strong></td>
                        <td>${escapeHtmlMutqin(st.halaqah)}</td>
                        <td>${st.jenis}</td>
                        <td>${bersihNomorSurah(st.surah)} (${st.ayatDari}-${st.ayatSampai})</td>
                        <td style="text-align: center;"><strong>${st.nilai}</strong><br><small>${st.predikat}</small></td>
                        <td style="text-align: center;">${st.validasi_ortu ? 'Tervalidasi' : 'Belum'}</td>
                    </tr>
                `).join('')
                : `<tr><td colspan="8" style="text-align:center; padding:15px;">Belum ada data setoran.</td></tr>`;

            const element = document.getElementById('pdfContainer');
            element.style.display = 'block';

            html2pdf().set({
                margin: 10,
                filename: `Laporan_Tahfidz_MUTQIN.pdf`,
                image: { type: 'jpeg', quality: 0.98 },
                html2canvas: { scale: 2 },
                jsPDF: { unit: 'mm', format: 'a4', orientation: 'landscape' }
            }).from(element).save().then(() => {
                element.style.display = 'none';
            }).catch(() => {
                element.style.display = 'none';
            });
        }

        // =========================================================================
        // 10. BOOT APLIKASI v3 (sesi anonim -> listener publik -> cek status)
        // =========================================================================
        (async function bootMutqin() {
            try {
                await authMod.ensureAuthSession();
            } catch (e) {
                const el = document.getElementById('statusKoneksiDb');
                if (el) el.innerText = '⚠️ Autentikasi gagal';
                console.warn('Autentikasi anonim gagal:', e);
                alert('Gagal membuka sesi anonim Firebase.\n\nPastikan Firebase Console → Authentication → Sign-in method → Anonymous berstatus Enabled.\n\nDetail: ' + (e && e.message ? e.message : e));
                return;
            }
            pasangPendengarPublik();
            try {
                // Cek status database. TIDAK ada password bawaan yang ditulis otomatis:
                // pada database baru, password pertama yang Anda masukkan saat login
                // Administrator lah yang menjadi password (alur Pengaturan Awal).
                const status = await authMod.readOnce('system/status');
                terinisialisasi = !!(status && status.terinisialisasi);
            } catch (e) {
                console.warn('Cek status awal gagal:', e && e.code);
                if (e && (e.code === 'PERMISSION_DENIED' || (e.message || '').indexOf('permission_denied') !== -1)) {
                    aturanTerkunci = true;
                }
            }
            segarkanTampilan();
        })();
