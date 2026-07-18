# Panduan Ringkas Dashboard Inti - BPS Kabupaten Lembata

## A. Memulai pertama kali

1. Buka folder `dashboard-inti-lembata`.
2. Pastikan file berikut tersedia:
   - `data/source/alokasi_web_se.xlsx`
   - `data/source/master_wilayah.csv`
   - `data/source/override_petugas.csv`
3. Jalankan `buat_mapping.cmd`.
4. Buka `data/generated/laporan_validasi.json` dan pastikan `status` bernilai `SIAP`.
5. Buka `dashboard-core/index.html` untuk memeriksa dashboard.
6. Jangan menerbitkan dashboard jika validasi mapping berstatus `GAGAL`.

## B. Update data berkala Lembata

Lakukan dengan urutan berikut:

1. **Mapping, target, dan alokasi petugas**
   - Unduh Excel Sub-SLS terbaru dari web SE.
   - Ganti `data/source/alokasi_web_se.xlsx`.
   - Jika ada pergantian petugas, perbarui `override_petugas.csv`.
   - Jalankan `buat_mapping.cmd` dan pastikan status `SIAP`.
2. **Jumlah usaha dan tidak ditemukan**
   - Jalankan updater jumlah usaha/tidak ditemukan yang digunakan BPS Lembata.
   - Pastikan jumlah usaha berasal dari sheet keseluruhan usaha dan outlier lebih dari 15 usaha per assignment menjadi 0.
3. **Progres FASIH**
   - Jalankan skrip penarikan progres pada halaman dashboard SE2026 setelah login.
   - Pastikan status Open, Draft, Submit, Reject, dan Approve terbaca sesuai kebutuhan dashboard.
4. **Bangunan kosong**
   - Jalankan skrip FASIH penarikan bangunan kosong.
   - Open dan Draft tidak dihitung; periksa audit cakupan agar tidak ada kecamatan/SLS terlewat.
5. **Pemeriksaan akhir**
   - Buka dashboard lokal.
   - Cocokkan target, progres, usaha, tidak ditemukan, dan bangunan kosong dengan sumber.
   - Commit dan push ke GitHub BPS Lembata.

## C. Menerbitkan perubahan dashboard inti

Gunakan bagian ini hanya jika tampilan atau logika bersama berubah.

1. Perbarui file bersama pada folder `dashboard-core`.
2. Uji dashboard Lembata sampai tidak ada error console dan data utama sesuai.
3. Jalankan `buat_rilis_inti.cmd`.
4. Ambil ZIP baru dari folder `release`.
5. Unggah ZIP tersebut ke GitHub Release BPS Lembata.
6. Berikan URL unduhan ZIP kepada satker pengguna.

Data khusus Lembata di folder `data` tidak dimasukkan ke rilis dashboard inti.

## D. Kapan file perlu diubah?

| Kejadian | File yang diperbarui |
|---|---|
| Unduhan web SE terbaru | `data/source/alokasi_web_se.xlsx` |
| PPL/PML diganti | `data/source/override_petugas.csv` |
| Nama wilayah atau Sub-SLS berubah | `data/source/master_wilayah.csv` |
| Tampilan/logika dashboard berubah | Isi folder `dashboard-core` |
| Hanya data harian berubah | Jalankan updater data, tidak perlu membuat rilis inti |

## E. Pemeriksaan minimum sebelum produksi

- `laporan_validasi.json` berstatus `SIAP`.
- Tidak ada kode Sub-SLS duplikat atau di luar kode satker 5308.
- Total prelist dan jumlah Sub-SLS masuk akal dibanding unduhan web SE.
- Override petugas masih benar.
- Modal PPL/PML menampilkan Sub-SLS yang sesuai.
- Dashboard dapat dibuka tanpa error JavaScript.
