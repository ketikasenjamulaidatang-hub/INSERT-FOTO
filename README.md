# Insert Foto Tiang (Batch & Manual ID)

## Rilis Terbaru

[![Rilis Terbaru](https://img.shields.io/github/v/release/ketikasenjamulaidatang-hub/INSERT-FOTO?label=Versi&sort=semver)](https://github.com/ketikasenjamulaidatang-hub/INSERT-FOTO/releases/latest)
[![Build Windows EXE](https://github.com/ketikasenjamulaidatang-hub/INSERT-FOTO/actions/workflows/build-exe.yml/badge.svg)](https://github.com/ketikasenjamulaidatang-hub/INSERT-FOTO/actions/workflows/build-exe.yml)

Unduh versi terbaru melalui tombol **Releases** atau unduh `InsertFotoTiang.exe` dari
[rilis terbaru](https://github.com/ketikasenjamulaidatang-hub/INSERT-FOTO/releases/latest).

Aplikasi desktop Windows (`.exe`) untuk memasukkan foto dokumentasi tiang secara otomatis ke template Excel laporan lapangan (seperti sheet `PHOTO TIANG 6m`, `FOTO TIANG 7m`, dan `FOTO TIANG 9m`) berdasarkan **ID Tiang**, keterangan foto, serta tanggal/waktu pada nama file.

## Fitur Utama
- **Mode Batch (dari Excel):** Membaca daftar ID Tiang dari sheet yang dipilih lalu mencocokkan folder dan foto secara otomatis.
- **Mode Input ID Manual:** Memproses ID tertentu saja (dipisah enter, koma, atau spasi) untuk revisi cepat atau foto yang baru masuk.
- **Pencocokan Folder & Nama File:** Mendukung struktur folder per ID Tiang beserta file yang memuat ID, keterangan (`AKSESORIS`, `LABEL`, `PONDASI`, `FULL`), dan tanggal/waktu; jika ada beberapa file dengan keterangan sama, dipilih yang terbaru.
- **Resize Otomatis & Kompresi Default:** Foto mengikuti batas lebar kolom dan tinggi sel/area merge (mode **Fit** menjaga proporsi tanpa memperbesar foto kecil). Kompresi JPEG aktif otomatis dengan default kualitas 72 dan target maksimal 90 KB per foto; daftar ID/kolom yang belum ditemukan juga dicatat.
- **Build `.exe` via GitHub Actions:** Menghasilkan `InsertFotoTiang.exe` di cloud tanpa perlu menginstal Python di laptop kerja.

## Struktur Repository
- `README.md` — Dokumentasi utama yang tampil di halaman depan repo.
- `app_foto_tiang.py` — Kode aplikasi GUI (Batch + Input ID Manual + Log Missing).
- `.github/workflows/build-exe.yml` — Workflow GitHub Actions untuk kompilasi `InsertFotoTiang.exe`.

## Cara Build `.exe` (Tanpa Install Python di Laptop Kerja)
1. Pastikan `app_foto_tiang.py` dan `.github/workflows/build-exe.yml` sudah ada di repo.
2. Buka tab **Actions** → pilih **Build Windows EXE** → klik **Run workflow**.
3. Setelah selesai, unduh artifact **`InsertFotoTiang-windows`** dan ekstrak `InsertFotoTiang.exe`.

## Cara Pakai Singkat
1. Siapkan **salinan** file Excel template (jangan langsung menimpa file master).
2. Jalankan `InsertFotoTiang.exe`.
3. Pilih file Excel, folder induk foto, nama sheet, dan baris awal ID.
4. Uji dulu dengan **Input ID Manual** (1–2 ID), lalu lanjutkan ke proses batch per kategori (`6m`, `7m`, `9m`).
5. Periksa file hasil `*_output.xlsx` dan log missing.

## Catatan
- Sesuaikan `KOLOM_MAP` di `app_foto_tiang.py` apabila posisi kolom (`B`, `C`, `D`, `E`) atau sel merge pada sheet berbeda.
- Untuk volume ribuan foto, proses per kategori/batch agar file Excel tetap stabil.
