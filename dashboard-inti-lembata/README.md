# Dashboard Inti SE2026 - BPS Kabupaten Lembata

Paket inti memiliki dua tanggung jawab:

1. Menjadi dashboard produksi BPS Kabupaten Lembata.
2. Menerbitkan ZIP `dashboard-core` yang dapat disinkronkan oleh satker lain.

## Update mapping Lembata

1. Ganti `data/source/alokasi_web_se.xlsx` dengan unduhan terbaru.
2. Perbarui `override_petugas.csv` bila ada pergantian petugas.
3. Jalankan `buat_mapping.cmd`.
4. Pastikan `data/generated/laporan_validasi.json` berstatus `SIAP`.

## Rilis perubahan dashboard

1. Perbarui file bersama di folder `dashboard-core`.
2. Uji dashboard Lembata.
3. Jalankan `buat_rilis_inti.cmd`.
4. Unggah ZIP dari folder `release` ke GitHub Release BPS Lembata.

Data khusus Lembata berada di folder `data` dan tidak dimasukkan ke ZIP dashboard inti.
