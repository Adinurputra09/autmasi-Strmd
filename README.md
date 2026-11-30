# Automasi Panel

Aplikasi desktop (Windows) untuk **mengotomasi input SKU dan Request Stock dari file Excel** ke aplikasi Storemode (ruparupa) yang berjalan di Windows Subsystem for Android (WSA). Dilengkapi verifikasi hasil Submit, pengulangan otomatis untuk SKU yang gagal, ganti login NIK otomatis, dan kendali jarak jauh lewat Telegram.

> Dibuat oleh **Adi Nurputra**.

---

## Daftar Isi

- [Fitur](#fitur)
- [Persyaratan](#persyaratan)
- [Instalasi](#instalasi)
- [Menyiapkan File Excel](#menyiapkan-file-excel)
- [Cara Pakai](#cara-pakai)
- [Alur Kerja per SKU](#alur-kerja-per-sku)
- [Mode Kecepatan](#mode-kecepatan)
- [Kalibrasi](#kalibrasi)
- [Ganti NIK Otomatis](#ganti-nik-otomatis)
- [Kendali via Telegram](#kendali-via-telegram)
- [Hotkey & Pengaman](#hotkey--pengaman)
- [File yang Dihasilkan](#file-yang-dihasilkan)
- [Pemecahan Masalah](#pemecahan-masalah)
- [Catatan Keamanan](#catatan-keamanan)
- [Disclaimer](#disclaimer)

---

## Fitur

- **Input massal dari Excel**: membaca kolom SKU dan Request Stock (`.xlsx` / `.xls`), tetap terbaca walau file sedang dibuka di Excel.
- **Verifikasi Submit**: memastikan SKU benar-benar masuk lewat OCR notifikasi *"Request Stock success"* dan perubahan warna tombol Submit (abu-abu → oranye → abu-abu).
- **Retry cerdas**:
  - Gagal sebelum Submit (fokus hilang, kolom tidak sesuai, SKU tidak termuat) → diulang.
  - Terbukti belum masuk setelah Submit → SKU yang sama diulang (maks. `max_retry_sku` kali).
  - Hasil tidak bisa dipastikan → dianggap terkirim (anti submit ganda) dan ditandai **"cek manual"**.
  - SKU yang tetap gagal dikumpulkan, lalu diulang dalam **ronde ulang** di akhir proses.
- **3 mode kecepatan**: Aman, Seimbang, Cepat.
- **Lanjutkan progres**: posisi terakhir tersimpan, bisa dilanjutkan setelah berhenti.
- **Ganti NIK otomatis** setiap N SKU (bawaan 300), login diambil dari Excel.
- **Telegram bot**: laporan progres dan kendali Mulai/Jeda/Lanjut/Berhenti; mendukung Chat ID **admin** dan **tamu**.
- **Kalibrasi titik klik** lewat GUI, bisa disimpan dan di-reset ke bawaan.
- **Riwayat input** tersimpan ke CSV dan tampil di GUI.
- **Auto-install library** yang belum terpasang saat aplikasi dijalankan.

## Persyaratan

| Kebutuhan | Keterangan |
|---|---|
| OS | Windows 10/11 dengan **Windows Subsystem for Android (WSA)** |
| Python | Python 3 (dengan `tkinter`, sudah termasuk di installer resmi python.org) |
| Aplikasi target | Storemode ruparupa terpasang di WSA |
| Tesseract OCR | *Opsional*, tetapi disarankan untuk verifikasi notifikasi sukses |

Library Python berikut dipasang otomatis saat pertama kali dijalankan: `openpyxl`, `xlrd`, `pyautogui`, `pyperclip`, `pygetwindow`, `keyboard`, `pillow`, `pytesseract`.

Jika pemasangan otomatis gagal, pasang manual:

```bash
pip install openpyxl xlrd pyautogui pyperclip pygetwindow keyboard pillow pytesseract
```

### Tesseract OCR (opsional)

1. Unduh dan pasang Tesseract untuk Windows.
2. Pastikan lokasinya sesuai pengaturan `tesseract_cmd` (bawaan: `C:\Program Files\Tesseract-OCR\tesseract.exe`).

Tanpa Tesseract, verifikasi hanya memakai **warna tombol Submit**.

## Instalasi

```bash
git clone https://github.com/<username>/<nama-repo>.git
cd <nama-repo>
python automasi_panel.py
```

Aplikasi membuat folder kerja `D:\macro` untuk menyimpan pengaturan, kalibrasi, riwayat, dan progres. Pastikan drive `D:` tersedia, atau ubah konstanta `FOLDER` di bagian atas `automasi_panel.py`.

> Jika hotkey global gagal terdaftar, jalankan terminal/aplikasi **sebagai Administrator**.

## Menyiapkan File Excel

Lokasi bawaan: `D:\macro\data_request.xlsx` (bisa diubah di menu **Pengaturan**).

**Sheet pertama**, baris pertama sebagai header (tidak peka huruf besar/kecil):

| SKU | Request Stock |
|---|---|
| 1000012345 | 10 |
| 1000067890 | 5 |

- Kolom `Request Stock` kosong → memakai `default_qty` (bawaan `10`).
- Baris dengan SKU kosong dilewati.
- Nama kolom bisa diganti lewat pengaturan `kolom_sku` dan `kolom_req`.

**Untuk fitur ganti NIK**, tambahkan kolom `NIK` dan `Password` (di sheet pertama, atau sheet lain, atau tentukan nama sheet lewat `sheet_nik`):

| NIK | Password |
|---|---|
| 12345678 | ******** |
| 87654321 | ******** |

## Cara Pakai

1. Jalankan `python automasi_panel.py`.
2. Buka menu **Pengaturan**: pilih file Excel, mode kecepatan, dan (opsional) Telegram / ganti NIK. Klik **Simpan Pengaturan**.
3. Buka menu **Kalibrasi**: tangkap titik klik **Cari SKU**, **Request Stock**, dan **Submit**, lalu **Simpan Kalibrasi**.
4. Buka aplikasi Storemode di WSA sampai halaman input Request Stock.
5. Buka menu **Kontrol** → klik **Mulai**. Setelah hitung mundur, jangan menyentuh mouse/keyboard selama proses berjalan.
6. Pantau progres di kartu **Status**, **Progress**, **SKU Saat Ini**, dan **Log Aktivitas**. Hasil per SKU tercatat di menu **Riwayat**.

Menu aplikasi: **Kontrol**, **Pengaturan**, **Kalibrasi**, **Riwayat**.

## Alur Kerja per SKU

1. Klik **Cari SKU** → isi SKU → baca ulang isi kolom → `Enter` → tunggu `delay_load_sku`.
2. Klik **Request Stock** → isi qty → baca ulang isi kolom.
3. Klik **Submit** → tunggu `delay_after_submit`.
4. **Verifikasi** (dimulai tepat setelah klik): OCR kata *"Request Stock success"* + warna tombol Submit.

## Mode Kecepatan

| Mode | Estimasi | Metode input | Keterangan |
|---|---|---|---|
| **Aman** | ≈ 8–10 dtk/SKU | Ketik langsung | Paling stabil. Tunggu cari SKU 2.5 dtk dan setelah Submit 3.0 dtk. |
| **Seimbang** | ≈ 4–5 dtk/SKU | Clipboard | Tunggu cari SKU 1.8 dtk dan setelah Submit 1.3 dtk. Jeda kecil dipangkas 50%. |
| **Cepat** | ≈ 3–4 dtk/SKU | Clipboard | Hanya untuk perangkat yang sudah terbukti cepat dan stabil. Cek **Riwayat** setelah selesai. |

Parameter yang diatur tiap mode: `metode_input`, `interval_ketik`, `delay_clipboard`, `jeda_kolom`, `delay_countdown`, `delay_load_sku`, `delay_after_submit`, `max_retry_fokus`, `delay_retry_fokus`, `max_retry_sku`, `delay_retry_sku`.

## Kalibrasi

Koordinat disimpan sebagai posisi **relatif** terhadap jendela aplikasi (0.0–1.0), sehingga tetap berlaku bila jendela dipindah. Titik utama:

| Kunci | Fungsi |
|---|---|
| `POS_CARI_SKU` | Kolom cari SKU |
| `POS_REQ_STOCK` | Kolom Request Stock |
| `POS_SUBMIT` | Tombol Submit |
| `REGION_NOTIF` | Area notifikasi sukses (bawaan: seluruh jendela) |
| `POS_BACK`, `POS_PROFIL`, `POS_SCROLL`, `POS_LOGOUT` | Navigasi ganti NIK |
| `POS_LOGIN_NIK`, `POS_LOGIN_PASS`, `POS_LOGIN_BTN` | Form login |
| `POS_HEADSET`, `POS_MENU_REQSTOCK` | Kembali ke menu Request Stock (**wajib dikalibrasi** bila ganti NIK aktif) |

Nilai kalibrasi hanya bisa diubah lewat tombol **Tangkap**, dengan opsi **Simpan** dan **Reset ke bawaan**. Gunakan **Tes Deteksi Submit** untuk memastikan deteksi warna bekerja.

## Ganti NIK Otomatis

Setelah `ganti_nik_tiap` SKU terinput (bawaan 300), aplikasi menjalankan:

`Back` → ikon **Profil** → gulir → **Logout** → login NIK berikutnya dari Excel → `Back` → ikon **Headset** → menu **Request Stock**.

Pengaturan terkait: `ganti_nik_aktif`, `ganti_nik_tiap`, `nik_ulang` (kembali ke NIK pertama setelah NIK terakhir), `kolom_nik`, `kolom_password`, `sheet_nik`, `scroll_metode` (`roda` / `seret`), `scroll_jumlah`. Password tidak pernah ditulis ke log.

## Kendali via Telegram

1. Buat bot lewat **@BotFather** dan salin token-nya.
2. Di menu **Pengaturan**, isi token, aktifkan **Aktifkan Telegram**, lalu ambil **Chat ID** admin (tersedia tombol bantu) dan klik **Simpan Pengaturan**.
3. (Opsional) Tambahkan Chat ID **tamu** (rekan) lewat tombol **Tambah**, lalu **Simpan Pengaturan**.

**Peran:**

- **Admin** (pemilik): menerima laporan, boleh mengontrol, dan satu-satunya yang bisa mengubah daftar tamu (hanya dari GUI).
- **Tamu**: menerima laporan dan boleh mengontrol dari Telegram.

**Perintah:**

| Perintah | Fungsi |
|---|---|
| `/status` | Progres terkini |
| `/laporan` | Laporan lengkap (terinput dan gagal) |
| `/mulai` | Mulai dari SKU nomor 1 |
| `/lanjutkan` | Lanjut dari progres tersimpan |
| `/jeda` | Jeda sementara |
| `/lanjut` | Lanjutkan setelah dijeda |
| `/berhenti` | Hentikan proses |
| `/id` | Tampilkan Chat ID |

Ringkasan progres dikirim tiap N SKU (`telegram_interval`, `0` = mati), dan notifikasi dikirim saat ada SKU yang gagal sampai percobaan terakhir (`telegram_notif_gagal`).

## Hotkey & Pengaman

| Kontrol | Fungsi |
|---|---|
| `ESC` | Hentikan proses |
| `F9` | Jeda / lanjutkan |
| Kursor ke **pojok kiri-atas layar** | Stop darurat (PyAutoGUI fail-safe) |

## File yang Dihasilkan

Semua disimpan di `D:\macro`:

| File | Isi |
|---|---|
| `pengaturan_aplikasi.json` | Semua pengaturan (termasuk token Telegram) |
| `kalibrasi.json` | Titik kalibrasi |
| `history_input.csv` | Riwayat hasil input per SKU |
| `progres_terakhir.json` | Posisi terakhir untuk fitur lanjutkan |
| `nik_state.json` | Status ganti NIK (urutan NIK dan hitungan SKU) |

## Pemecahan Masalah

| Masalah | Solusi |
|---|---|
| Aplikasi target tidak terdeteksi | Pastikan WSA berjalan. Periksa `exe_path`, `launch_uri`, atau isi `window_title`. |
| Teks masuk ke kolom yang salah / fokus hilang | Naikkan ke mode **Aman**, atau kalibrasi ulang titik klik. |
| Verifikasi selalu "tidak pasti" | Pasang Tesseract dan cek `tesseract_cmd`; sesuaikan `ambang_abu` dan `kata_sukses`, lalu jalankan **Tes Deteksi Submit**. |
| Hotkey tidak berfungsi | Jalankan sebagai Administrator. |
| File Excel tidak terbaca | Periksa path dan nama kolom `SKU` / `Request Stock` di Pengaturan. |
| Telegram: "Chat ini belum diizinkan" | Tambahkan Chat ID tersebut sebagai tamu lewat GUI, lalu simpan pengaturan. |

## Catatan Keamanan

- `pengaturan_aplikasi.json` berisi **token bot Telegram**. Jangan commit ke repo publik.
- File Excel berisi **NIK dan password**. Jangan unggah ke GitHub.
- Tambahkan ke `.gitignore` bila folder kerja berada di dalam repo:

  ```gitignore
  pengaturan_aplikasi.json
  kalibrasi.json
  history_input.csv
  progres_terakhir.json
  nik_state.json
  *.xlsx
  *.xls
  ```

## Disclaimer

Alat ini mengendalikan mouse dan keyboard secara otomatis. Gunakan hanya pada akun dan data yang berhak Anda akses, serta sesuai kebijakan perusahaan. Penulis tidak bertanggung jawab atas kesalahan input atau dampak lain dari penggunaan alat ini. Selalu periksa **Riwayat** dan SKU bertanda **cek manual** setelah proses selesai.

**Adi Nurputra**

## 💰 Dukung Saya

[![BuyMeACoffee](https://img.shields.io/badge/Buy%20Me%20a%20Coffee-ffdd00?style=for-the-badge&logo=buy-me-a-coffee&logoColor=black)](https://buymeacoffee.com/adinurputra09)
