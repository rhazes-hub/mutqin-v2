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
| `migrasi.html` | Alat migrasi data lama (**opsional** — hanya bila memindahkan data versi sebelumnya) |
| `firebase-rules.json` | Aturan keamanan database (dipasang di Firebase Console) |
| `uji-stub.js` | Data palsu untuk mencoba aplikasi tanpa menyentuh database asli (`index.html?uji=stub`) |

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

## Langkah pemasangan — DATABASE BARU (kosong) — ± 10 menit

> Database Anda baru dan masih kosong → **tidak perlu migrasi apa pun**. Ikuti urutan ini.
> Bila nanti perlu memindahkan data dari aplikasi versi lama, lihat bagian migrasi di bawah.

### Langkah 1 — Unggah file ke GitHub

1. Buka repository GitHub (cabang `main`).
2. Tambahkan **semua file di folder ini** ke root repository, dan timpa `index.html` lama.
3. Pastikan GitHub Pages aktif (Settings → Pages → Source: `main` / root). URL aplikasi tidak berubah.

### Langkah 2 — Wajib: pasang aturan keamanan (rules)

> ⚠️ Database baru secara bawaan **terkunci** — aplikasi akan menampilkan banner merah
> "🔒 Database masih TERKUNCI" sampai langkah ini selesai. Normal, hanya 1 menit.

1. Buka `firebase-rules.json` di repository ini, **salin seluruh isinya**.
2. Firebase Console → **Realtime Database → Rules** → hapus aturan lama → tempel → **Publish**.

### Langkah 3 — Aktifkan Anonymous Authentication

Firebase Console → **Authentication → Sign-in method → Add provider → Anonymous → Enable**.

### Langkah 4 — Pengaturan Awal (sekali saja)

1. Buka aplikasi → akan muncul banner **"🆕 Database baru terdeteksi — mulai dengan Pengaturan Awal"**.
2. Pilih **"Administrator"** pada dropdown *Masuk Sebagai*, masukkan **password pilihan Anda**,
   lalu tekan tombol masuk → **password pertama itulah yang menjadi password Administrator**.
   (Sengaja tidak ada password bawaan — aman karena hanya Anda yang melakukannya lebih dulu.)
3. Urutan mengisi data di menu Administrator:
   **Kelompok Halaqah** (nama + ruang) → **Akun Guru** (nama, halaqah, password) →
   **Data Siswa** (nama, halaqah, tingkatan, PIN siswa — PIN diatur saat menambahkan).
4. Bila suatu saat perlu memindahkan data dari aplikasi versi lama: buka `migrasi.html`
   (sekali saja) — **PIN/password lama tetap berlaku** karena ikut dikonversi ke hash, dan
   menjalankan migrasi dua kali tidak pernah me-reset PIN.

### Langkah 5 — Beres-beres akhir

1. Firebase Console → Realtime Database → bila ada node lama **`mutqin_data`** (versi 1)
   dan tidak dibutuhkan lagi, hapus untuk menghemat penyimpanan.
2. **Hapus database secret legacy** bila pernah dicatat: ikon ⚙️ di Realtime Database →
   Database Secrets → hapus secret lama (`MOxx...`). Aplikasi tidak memakainya.
3. Hapus `migrasi.html` dari GitHub bila tidak dipakai (opsional).
4. (Opsional, hardening ekstra) Aktifkan **App Check** dengan reCAPTCHA v3 agar hanya
   aplikasi milik Anda yang bisa memanggil Firebase.

---

## Yang dilindungi aturan keamanan baru

| Node | Siapa boleh baca | Siapa boleh tulis |
|---|---|---|
| `halaqah`, `guru`, `siswa` (nama) | semua yang login | admin; guru untuk siswa di halaqahnya |
| `akunSiswa` / `akunGuru` / `akunAdmin` (hash PIN) | **tidak seorang pun** | admin / guru (halaqah sendiri) |
| `uidToUser` (binding peran) | tidak seorang pun | perangkat sendiri, **hanya jika hash PIN cocok** |
| `setoran` | siswa: miliknya • guru: halaqahnya • admin: semua | guru (halaqahnya) • admin; siswa hanya boleh menekan "validasi orang tua" pada setorannya sendiri |
| `tasmi`, `ujian`, `hasilUjian` | siswa: miliknya • guru/admin | guru/admin |
| `pengumumanUmum` | semua yang login | admin |
| `pengumumanHalaqah` | guru semua; siswa halaqahnya | guru (halaqahnya) • admin |
| `pengaturan`, `kelas6`, `draftUjian` | guru/admin | admin / guru (draft-nya sendiri) |

Login kini diverifikasi **di server**: PIN yang salah ditolak Firebase (bukan hanya di browser),
dan tidak ada lagi PIN/password yang bisa dibaca orang dari database.

## Cara kerja keamanan (ringkas)

1. Setiap perangkat masuk lewat **Anonymous Authentication** (gratis) → mendapat `uid` permanen.
2. Login tidak lagi membandingkan PIN di browser. Aplikasi mengirim **hash SHA-256** PIN ke
   satu titik tulis yang dijaga rules; Firebase membandingkan dengan hash tersimpan.
   Salah → **server menolak**.
3. Setelah login, `uid` terikat peran di `uidToUser/<uid>`; semua rules membaca binding ini —
   tidak ada cara mendapat akses admin tanpa password admin.
4. PIN tersimpan sebagai hash + pepper di node yang **tidak bisa dibaca siapa pun**.
   Karena itu daftar PIN tidak lagi ditampilkan; ganti PIN lewat tombol **Edit** — PIN lama
   tetap berlaku sampai diganti.

## Batas paket gratis (Spark) — dan posisi kita

| Batas | Nilai | Kondisi v3 |
|---|---|---|
| Penyimpanan | 1 GB | Data sekolah bertahun-tahun pun ± beberapa MB |
| Unduhan/bulan | 10 GB | Turun ± 95% dibanding versi lama |
| Koneksi simultan | 100 | Koneksi hanya aktif saat aplikasi terbuka |

Indikator kapasitas tersedia di menu 🔒 Keamanan Admin (menampilkan estimasi unduhan per peran).

## Fitur yang berubah (dan alasannya)

| Perubahan | Alasan |
|---|---|
| PIN/password tidak lagi tampil di daftar | Dulu PIN semua siswa bisa dibaca siapa pun dari database; kini ter-hash & tersembunyi. Ganti PIN lewat tombol Edit. |
| Tidak ada lagi password admin bawaan | Password pertama dibuat oleh Anda saat login pertama (lebih aman daripada bawaan `@123456`). |
| Pengumuman admin/guru dipisah dua node | Agar rules bisa membatasi siapa membaca apa; tampilan & filter sama seperti dulu. |
| Riwayat ujian siswa dari salinan per siswa (`hasilUjian`) | Portal siswa jauh lebih hemat unduhan; tampilan sama. |

Semua fitur lain — input setoran + dropdown 114 surah, auto-predikat Mumtaz–Mardud,
validasi orang tua real-time, lembar ujian (naik/menetap otomatis, lompat syahadah,
"perbarui surat semua siswa"), antrian tasmi' 5 aspek + surat keterangan berkop,
laporan kelas 6 Juz 29–30, pembagian kelompok + PDF lanskap, monitoring admin,
impor Excel, export Excel/PDF — tetap ada dan berperilaku sama.

## Menyambungkan halaman HTML lain

Muat dalam urutan ini (semuanya tersedia global, path otomatis di bawah `mutqin_v2/`):

```html
<script src="https://www.gstatic.com/firebasejs/10.14.1/firebase-app-compat.js"></script>
<script src="https://www.gstatic.com/firebasejs/10.14.1/firebase-auth-compat.js"></script>
<script src="https://www.gstatic.com/firebasejs/10.14.1/firebase-database-compat.js"></script>
<script src="config.js"></script>
<script src="auth.js"></script>
```

Gunakan `MUTQIN_CONFIG`, `mutqinDb`, `ensureAuthSession()`, `dbRef("nama_node")`, `readOnce`,
`setNode`, `updateNode`, `updateMulti`, `pushNode`, `removeNode`, dan `MutqinAuthModule`.

## Mencoba tanpa menyentuh database asli

Buka `index.html?uji=stub` — aplikasi berjalan dengan database palsu di browser
(admin: `@123456`, guru: `123456`, siswa: `12345` — hanya data uji di browser tersebut).
Hapus data uji: console browser → `localStorage.removeItem('mutqin_stub_db')`.
