# Catatan versi — Laporan Pengawasan

Nomor versi ada di file `VERSION`. Tiap versi punya rilis di halaman **Releases** GitHub
(`laporan-pengawasan-v<VERSION>`) berisi `LaporanPengawasan.exe`.

- Versi final (mis. `1`, `2`) **dikunci**: kalau tag-nya sudah ada, workflow tidak menimpanya.
- Versi beta (mis. `2-beta`) diperbarui setiap push, untuk dicoba sebelum dijadikan final.

## Rollback ke versi sebelumnya

**Aplikasi (.exe):** buka Releases, pilih rilis versi lama (mis. *Laporan Pengawasan v1*), download
`LaporanPengawasan.exe`, ganti exe yang sekarang. Data kontrak, logo dan pengaturan tetap aman karena
disimpan terpisah di `%APPDATA%\laporan-pengawasan\` (dipakai bersama oleh semua versi).

**Kode:** setiap versi final punya tag git.
```bash
git checkout laporan-pengawasan-v1          # lihat / jalankan kode v1
git checkout -b perbaikan-v1 laporan-pengawasan-v1   # lanjut kerja dari v1
```

## v2-beta (dalam pengembangan)

- **Dashboard** di awal aplikasi (Civil AI Workspace): Laporan Pengawasan, Laporan Fisik; Quantity & RAB dan
  Rekap CAD menyusul. Tombol "◀ Dashboard" di setiap halaman.
- **Laporan Fisik** (`scripts/laporan_fisik.py`), untuk pembuat maupun pemeriksa laporan fisik:
  - Cek kesalahan: total bobot item, rencana kurva S (100%, tidak turun), progres item melebihi volume /
    negatif / turun, realisasi turun / > 100%, minggu tanpa progres, deviasi terlambat > 10%, tanggal minggu
    tidak bersambung, sel error Excel (#REF!, #NAME?, …), rumus belum terhitung. Hasil juga ke
    `LAPORAN FISIK/CEK LAPORAN FISIK - <paket>.txt`.
  - Kurva S rencana vs realisasi (kontrak awal + addendum): PNG, PDF, dan XLSX dengan grafik Excel.
  - Input progres mingguan: tabel item per minggu (volume, s/d lalu, minggu ini, s/d ini, %), isi dengan klik
    dua kali, "Selesaikan item terpilih" = sisa volume, peringatan merah bila melebihi volume, sel berisi rumus
    dikunci. Simpan = cadangkan file ke `_cadangan/`, tulis langsung ke XML sheet Mingguan (gambar, grafik, format
    tetap utuh), lalu Excel menghitung ulang & menyimpan (Windows).
  - Cetak PDF (Windows + Excel): pilih bagian Cover, Checklist, RAB, MC-0, CCO, MC-100, Kurva S, Bulanan,
    Mingguan (pilih minggu: kolom minggu lain disembunyikan di salinan), Harian → satu PDF per paket.
  - Menyusul: harian dari mingguan.
- Sistem versi: file `VERSION`, versi tampil di judul aplikasi, rilis beta terpisah dari versi final.

## v1 — 19 Nov 2026 (commit `11d8535`, tag `laporan-pengawasan-v1`)

- GUI 3 tab: Data kontrak & logo, Laporan fisik (cek kelengkapan + pilih paket), AI & periode.
- Output: Laporan Mingguan, Laporan Bulanan (pilih periode), Laporan Akhir, PPT Mingguan/Bulanan
  (1 file per periode), Laporan Lengkap (1 PDF).
- Narasi PPT oleh AI lokal (Ollama, default `qwen3:4b-instruct`) dengan pemeriksaan angka.
- Exe standalone Windows (PyInstaller, dibangun GitHub Actions).
