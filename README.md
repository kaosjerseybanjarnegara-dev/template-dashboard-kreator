# Template Dashboard Kreator — Backend Apps Script

Backend Google Apps Script untuk dashboard kreator/afiliasi TikTok Shop.
Satu deployment = satu toko. Template ini tidak terikat toko mana pun:
semua pengaturan per toko ada di sheet **Config**, bukan di kode.

## Yang dilakukan backend ini

- Auto-scan folder Google Drive tiap 15 menit untuk file ekspor Seller Center
  (`.xlsx` dan Google Sheets): file Materi Campaign (per video) dan
  Analitik Produk (GMV per produk).
- Dedup satu baris per video per file, migrasi data lama aman dijalankan ulang.
- Cache laporan, invalidasi otomatis saat ada impor baru.
- Endpoint Web App (`doGet`) yang mengembalikan laporan JSON untuk frontend
  dashboard: GMV, spend, order, CIR, daftar kreator, dan video.
- GMV memakai basis total (langsung + tidak langsung) bila kolomnya ada di
  file Analitik Produk; fallback ke kolom langsung bila tidak ada.

## Setup per toko (±10 menit)

1. Buat Google Spreadsheet baru, misalnya `Dashboard Kreator - <Nama Toko>`.
2. Buka **Extensions → Apps Script**, hapus isi `Code.gs` bawaan,
   paste seluruh isi `Code.gs` dari repo ini, simpan.
3. Reload spreadsheet. Muncul menu **Dashboard Kreator**.
4. Jalankan **Siapkan database (baru)**. Sheet Creator, Video,
   Performance_Snapshot, Product_Snapshot, Config, dan Import_Log dibuat.
5. Buka sheet **Config**, isi:
   - `internal_account` — username TikTok akun seller toko ini.
     Cara termudah: menu **Tambah akun seller**, ketik username-nya
     (tanpa @). Jalankan lagi untuk akun seller kedua. Bisa juga edit
     barisnya manual di sheet Config, satu baris per akun.
   - `drive_folder` — ID folder Drive tempat file ekspor ditaruh
     (atau pakai menu **Atur folder Drive**).
   - `funnel_spreadsheet` — *opsional*. ID spreadsheet funnel bila order
     summary ingin diambil dari sheet `Riwayat` (kolom Tanggal, Kanal,
     Order; kanal `Video Seller` / `Video Afiliasi`). Kosongkan bila
     tidak punya; order otomatis memakai data per video Materi Campaign.
6. Jalankan menu **Pasang auto-scan (15 menit)**, setujui izin akses
   Drive dan Spreadsheet saat diminta.
7. Taruh file ekspor Seller Center di folder Drive tersebut. Nama file
   harus memuat dua tanggal `YYYYMMDD` dengan pemisah `-`,
   contoh `Materi Campaign 20261203_-_20261203.xlsx`.
8. Deploy Web App: **Deploy → New deployment → Web app**,
   *Execute as: Me*, *Who has access: Anyone*. Salin URL `/exec`.
9. URL `/exec` itu yang dipakai frontend dashboard sebagai alamat API.

## Catatan

- File ekspor yang dikenali dari header kolomnya (Bahasa Indonesia,
  sesuai ekspor Seller Center TikTok Shop Indonesia).
- Spend di laporan sudah termasuk PPN 11% (`PPN = 1.11` di atas `Code.gs`;
  ubah bila kebijakan pajak toko berbeda).
- Data sebelum `CUTOFF_YMD` (default `2026-01-01`) diabaikan saat impor;
  ubah di atas `Code.gs` bila perlu data lebih lama.
- Jangan commit ID spreadsheet, ID folder, atau URL `/exec` toko mana pun
  ke repo ini. Itu semua milik masing-masing toko.
- Update template: ganti `Code.gs` dengan versi repo terbaru, lalu
  **Deploy → Manage deployments → Edit → New version**. Config dan data
  di spreadsheet tidak tersentuh.

## Struktur repo

- `Code.gs` — seluruh backend, satu file.
- `README.md` — dokumen ini.
