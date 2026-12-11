# 📗 MUTQIN v3 — Panduan Upgrade Aplikasi

Versi baru yang **lebih ringan, lebih aman, hemat kuota Firebase, dan tetap gratis**.
Seluruh fitur versi sebelumnya dipertahankan (setoran harian, validasi orang tua, tasmi',
ujian kenaikan, kelas 6, pembagian kelompok, pengumuman, surat & kop, export Excel/PDF,
3 peran: siswa / guru / administrator).

| File | Fungsi |
|---|---|
| `index.html` | Aplikasi utama (halaman yang sama seperti sebelumnya) |
| `styles.css` | Gaya tampilan ringan (pengganti Tailwind CDN) |
| `config.js` | Konfigurasi Firebase project `mutqin-v2-3ddad` |
| `auth.js` | Sesi anonim + hash PIN + modul `MutqinAuthModule` |
| `app.js` | Seluruh logika aplikasi |
| `migrasi.html` | Alat migrasi data lama (dipakai **satu kali**, lalu boleh dihapus) |
| `firebase-rules.json` | Aturan keamanan database (dipasang di Firebase Console) |
| `uji-stub.js` | Data palsu untuk mencoba aplikasi tanpa koneksi data asli (`index.html?uji=stub`) |

---

## Mengapa versi ini tidak akan "kena peringatan" Firebase lagi

Versi lama melakukan **dua hal yang sangat boros kuota**:

1. **Satu listener di seluruh database** (`mutqin_data`) — setiap perangkat yang membuka
   aplikasi mengunduh **seluruh** data (semua siswa, semua riwayat setoran/tasmi/ujian),
   dan mengunduh ulang setiap ada 1 perubahan kecil.
2. **Satu `set()` seluruh database setiap kali menyimpan** — menambah 1 catatan setoran =
   menulis ulang seluruh database, dan semua perangkat lain mengunduhnya lagi penuh.

Akibatnya kuota unduhan 10 GB/bulan (paket gratis Spark) cepat habis dan Firebase mengirim
email/peringatan penggunaan. Contoh: database 1 MB × 30 perangkat × buka 3×/hari ≈ **2,7 GB
unduhan per hari**.

**Versi 3:**

- Data dipecah ke node kecil (`setoran`, `tasmi`, `ujian`, dst.) dan setiap penyimpanan hanya
  menulis **path yang berubah saja** (bukan seluruh database).
- Listener **per peran**: portal siswa hanya mengunduh data siswa itu sendiri (± beberapa KB),
  guru hanya data halaqahnya, admin seluruh data. Perangkat yang hanya membuka halaman login
  hanya mengunduh daftar nama (ringan).
- Pustaka Excel/PDF (± 2 MB) baru diunduh **saat tombol export ditekan**, tidak saat membuka aplikasi.
- Tailwind CDN (yang memunculkan peringatan *"cdn.tailwindcss.com should not be used in production"*)
  diganti `styles.css` buatan sendiri — konsol bersih, muat awal jauh lebih kecil.

Hasil: pemakaian unduhan turun ke **1–5% dari sebelumnya**, jauh dari batas kuota gratis.

---

## Langkah pemasangan (± 15 menit)

### Langkah 1 — Unggah file ke GitHub

1. Buka repository GitHub tempat aplikasi lama berada (cabang `main`).
2. Tambahkan **semua file di folder ini** ke root repository (sejajar dengan `index.html` lama).
3. Timpa (replace) `index.html` lama dengan `index.html` versi baru.
4. File lama `index-fixed.html` (bila masih ada) boleh dihapus atau dibiarkan — tidak dipakai lagi.
5. Pastikan GitHub Pages aktif (Settings → Pages → Source: `main` / root). URL aplikasi tidak berubah.

### Langkah 2 — Aktifkan Anonymous Authentication

Firebase Console → **Authentication → Sign-in method → Add provider → Anonymous → Enable**.
(Kemungkinan sudah aktif dari versi sebelumnya — cukup pastikan.)

### Langkah 3 — Migrasi data (sekali saja)

1. Buka `https://URL-APLIKASI-ANDA/migrasi.html`.
2. Tunggu "✅ Sesi anonim aktif".
3. Isi **Password Administrator baru** (bisa dikosongkan untuk memakai password lama).
4. Klik **🔍 Baca & Periksa Data Lama** — muncul ringkasan jumlah data.
5. Klik **🚚 Jalankan Migrasi Sekarang** dan tunggu "MIGRASI SELESAI".
6. Buka aplikasi utama → login **Administrator** dengan password tadi → periksa data.
   - PIN/password siswa & guru **tetap sama** seperti dulu (kini tersimpan sebagai hash).
7. Catat penting: **PIN kini ter-hash**, sehingga tidak bisa dilihat lagi di daftar.
   Untuk memberi tahu PIN siswa, gunakan tombol **Edit** → isi "PIN Baru". PIN lama masih
   berlaku sampai diganti.

> Database benar-benar baru (kosong)? Tidak perlu migrasi — login Administrator pertama kali
> dengan password apa pun akan menjadikannya password Administrator (bawaan `@123456`
> bila aplikasi dibuka lebih dulu tanpa login). Segera ganti di menu 🔒 Keamanan Admin.

### Langkah 4 — Pasang aturan keamanan baru (WAJIB)

1. Buka `firebase-rules.json` di repository, **salin seluruh isinya**.
2. Firebase Console → **Realtime Database → Rules** → hapus aturan lama → tempel → **Publish**.
3. Cek panel **Usage** tidak melompat naik — aturan baru juga membatasi siapa boleh membaca apa.

Yang diberikan aturan baru:

| Node | Siapa boleh baca | Siapa boleh tulis |
|---|---|---|
| `halaqah`, `guru`, `siswa` (nama) | semua yang login | admin; siswa/guru di halaqahnya |
| `akunSiswa` / `akunGuru` / `akunAdmin` (hash) | **tidak seorang pun** | admin / guru (halaqah sendiri) |
| `uidToUser` (binding peran) | tidak seorang pun | perangkat sendiri, **hanya jika hash PIN cocok** |
| `setoran` | siswa: miliknya • guru: halaqahnya • admin: semua | guru (halaqahnya) • admin; siswa hanya boleh menekan "validasi orang tua" pada setorannya sendiri |
| `tasmi`, `ujian`, `hasilUjian` | siswa: miliknya • guru/admin | guru/admin |
| `pengumumanUmum` | semua yang login | admin |
| `pengumumanHalaqah` | guru semua; siswa halaqahnya | guru (halaqahnya) • admin |
| `pengaturan`, `kelas6`, `draftUjian` | guru/admin | admin / guru (draft-nya sendiri) |

Login pun kini diverifikasi **di server**: PIN yang salah ditolak Firebase (bukan hanya
ditolak di browser), dan tidak ada lagi PIN/password yang bisa dibaca orang dari database.

### Langkah 5 — Beres-beres akhir

1. **Ganti password Administrator** di menu 🔒 Keamanan Admin (meminta password lama sebagai konfirmasi).
2. Firebase Console → Realtime Database → hapus node **`mutqin_data`** (node versi lama)
   bila masih ada — data sudah pindah, menghapusnya menghemat penyimpanan.
3. **Hapus database secret legacy** bila pernah dicatat: Firebase Console → ikon gerbang
   ⚙️ di Realtime Database → Database Secrets → hapus secret lama (`MOxx...`). Aplikasi tidak memakainya.
4. Hapus `migrasi.html` dari GitHub (opsional, sudah tidak diperlukan).
5. (Opsional, hardening ekstra) Aktifkan **App Check** dengan reCAPTCHA v3 agar hanya
   aplikasi milik Anda yang bisa memanggil Firebase. Ikuti wizard di Firebase Console → App Check.

---

## Cara kerja keamanan (ringkas)

1. Setiap perangkat masuk lewat **Anonymous Authentication** (gratis, tanpa daftar email) →
   mendapat `uid` permanen.
2. Login siswa/guru/admin tidak lagi membandingkan PIN di browser. Aplikasi mengirim
   **hash SHA-256** PIN ke satu titik tulis yang dijaga rules; Firebase membandingkan dengan
   hash tersimpan. Salah → **server menolak**.
3. Setelah login berhasil, `uid` terikat peran di `uidToUser/<uid>` (menulis ulang butuh
   hash yang benar lagi). Semua rules membaca binding ini — jadi tidak ada cara "dapat akses
   admin" tanpa password admin.
4. PIN disimpan sebagai hash + pepper, node-nya **tidak bisa dibaca siapa pun**
   (termasuk siswa yang iseng buka console). Karena itu daftar PIN tidak lagi ditampilkan;
   ganti/reset PIN lewat tombol Edit — PIN baru langsung aktif.

## Batas paket gratis (Spark) — dan posisi kita

| Batas | Nilai | Kondisi v3 |
|---|---|---|
| Penyimpanan | 1 GB | Data sekolah bertahun-tahun pun ± beberapa MB |
| Unduhan/bulan | 10 GB | Turun ± 95% dibanding v2 |
| Koneksi simultan | 100 | Koneksi hanya aktif saat aplikasi terbuka |

Indikator kapasitas tetap tersedia di menu 🔒 Keamanan Admin (kini juga menampilkan
estimasi unduhan **per peran**).

## Fitur yang berubah (dan alasannya)

| Perubahan | Alasan |
|---|---|
| PIN/password tidak lagi tampil di daftar | Dulu PIN semua siswa bisa dibaca siapa pun dari database; kini ter-hash & tersembunyi. Ganti PIN lewat Edit. |
| "Mode pengelompokan (syahadah/gabungan)" tetap nonaktif | Sudah dinonaktifkan di versi "fixed" sebelumnya; perilaku sama. |
| Pengumuman admin/guru dipisah dua node | Agar rules bisa membatasi siapa membaca apa; tampilan & filter sama seperti dulu. |
| Riwayat ujian siswa kini dari salinan per siswa (`hasilUjian`) | Portal siswa jauh lebih hemat unduhan; tampilan sama. |

Semua fitur lain — input setoran + dropdown 114 surah, auto-predikat Mumtaz–Mardud,
validasi orang tua real-time, lembar ujian (naik/menetap otomatis, lompat syahadah,
"perbarui surat semua siswa"), antrian tasmi' 5 aspek + surat keterangan berkop,
laporan kelas 6 Juz 29–30, pembagian kelompok + PDF lanskap, monitoring admin,
impor Excel, export Excel/PDF — tetap ada dan berperilaku sama.

## Menyambungkan halaman HTML lain (sesuai catatan Anda sebelumnya)

Struktur sama seperti sebelumnya, cukup muat dalam urutan ini:

```html
<script src="https://www.gstatic.com/firebasejs/10.14.1/firebase-app-compat.js"></script>
<script src="https://www.gstatic.com/firebasejs/10.14.1/firebase-auth-compat.js"></script>
<script src="https://www.gstatic.com/firebasejs/10.14.1/firebase-database-compat.js"></script>
<script src="config.js"></script>
<script src="auth.js"></script>
```

Lalu gunakan `MUTQIN_CONFIG`, `mutqinDb`, `ensureAuthSession()`, `dbRef("nama_node")`,
`readOnce`, `setNode`, `updateNode`, `updateMulti`, `pushNode`, `removeNode`, dan
`MutqinAuthModule` — semuanya tersedia global, path otomatis di bawah `mutqin_v2/`.

## Mencoba tanpa data asli

Buka `index.html?uji=stub` — aplikasi berjalan dengan database palsu di browser
(admin: `@123456`, guru: `123456`, siswa: `12345`). Data asli tidak tersentuh.
Hapus data uji: buka console browser → `localStorage.removeItem('mutqin_stub_db')`.
