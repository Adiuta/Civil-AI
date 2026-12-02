# Catatan lanjutan — Civil AI Workspace

Dokumen ini adalah "memori" proyek untuk sesi/chat baru Claude Code. Baca dulu sebelum mengubah kode.

## Pengguna & cara kerja
- Pengguna: insinyur sipil Indonesia (konsultan pengawas). **Balas dalam Bahasa Indonesia**, ringkas, praktis.
- Siklus standar tiap permintaan:
  1. implementasi → 2. uji (`app_laporan.py --cek`, `--uji`, `cek_privasi.py`, uji UI Qt) → 3. update
     `skills/laporan-pengawasan/CHANGELOG.md` (bagian `v2-beta`) → 4. commit → 5. push ke branch
     `ccr-4a35d140-4cjspa` → 6. jalankan workflow `build-exe.yml` (workflow_dispatch, ref branch tsb) → 7. pantau
     `gh api repos/adiuta/civil-ai/actions/workflows/build-exe.yml/runs?per_page=1` → 8. laporkan nomor build.
- Bila pengguna bilang "keep dulu / jangan build" (atau belum meminta commit/build): jangan commit/push/build sampai diminta.
- Tanya dulu sebelum keputusan besar; jangan buat PR kecuali diminta.

## Aturan tetap (wajib)
- Push hanya ke branch `ccr-4a35d140-4cjspa`.
- Akhir pesan commit memakai trailer sesi aktif yang diberikan sistem. Jangan tulis ID model di commit/kode.
- Judul commit **netral** (masuk ke `versi.json` publik): tanpa nama proyek, dinas, kontraktor, orang.
- **Privasi** (permintaan pengguna): "jangan bagikan ke siapapun termasuk ke Anthropic". Tidak boleh ada nama
  pekerjaan, dinas, kontraktor, konsultan (data kontrak) di bank data / template Excel / Word / file bawaan / repo.
  `scripts/cek_privasi.py` jalan di CI sebelum build (build gagal bila ada temuan).
- Jangan commit: tanda tangan (`src/tanda tangan*`), DATA KONTRAK terisi, file sampel laporan pengguna, file ESTIMA.
- Jangan ubah file Google Drive pengguna tanpa izin. File sampel hanya di scratchpad, tidak ke git.
- Pengumpulan data/learning hanya **opt-in** (pengiriman diam-diam ditolak).
- Email/identitas pengguna jangan dimasukkan ke file atau layanan luar.

## Struktur terkini (PySide6 / Qt6)
`skills/laporan-pengawasan/` — aplikasi Windows "Civil AI Workspace" (Python + **PySide6-Essentials / Qt6**, exe via
PyInstaller di GitHub Actions). `VERSION` = `2-beta`. Data pengguna di `%APPDATA%\laporan-pengawasan\`
(`gui.json` = konfigurasi umum, `data\` = data aplikasi).

### Modul UI modular (`scripts/ui.py` → `scripts/gui/`)
- `scripts/ui.py`: facade kompatibel ke paket `scripts/gui/`.
- `scripts/gui/tema.py`: palet iOS Terang/Gelap/Sistem (`PALET`), QSS termasuk gaya tombol `judul_klik`, `lipat_header`, `segmen`, `nav`.
- `scripts/gui/komponen.py`: `Kartu`, `Grup`, `GrupLipat`, `SegmenPilihan`, `NotebookSegmen`, `DashboardProyek` (halaman Level 2 berisi pencarian, daftar proyek bertumpuk dengan status `Pil`, progress bar, menu `⋯`, dan tombol buat proyek tanpa kartu generate), dll.
- `scripts/gui/dialog_proyek.py`: `DialogProyek`, `JendelaFoto` (4 slot foto mingguan), `DialogPeriode` (tanda `✓ di Excel` & centang otomatis periode baru), `JendelaUpdate`, dan `DialogSetupPengawasan` (wizard 3 langkah untuk proyek baru).
- `scripts/gui/dialog_fisik.py`: seluruh dialog Laporan Fisik versi Qt (`JendelaLengkap`, `JendelaKurvaS`, `JendelaCCO`, `JendelaMasukan`, dll.).
- `scripts/gui/proyek_fisik.py`: `GudangFisik`, `deteksi_tahap_excel()`, `ringkas_tahap()` untuk menyimpan daftar proyek Laporan Fisik di `data\fisik\proyek\`.

### Alur bertingkat aplikasi (`scripts/gui_laporan.py`)
1. **Level 1 (`Beranda`)**: 3 kartu modul (`Laporan Pengawasan`, `Laporan Fisik`, `Estimasi RAB`) + `Lanjutkan Cepat (Proyek Aktif Terakhir)`.
2. **Level 2 (`DashboardProyek`)**: daftar proyek tersimpan + tombol **`+ Buat Proyek`** (`kartu_jenis=()`, tanpa kartu generate). `tampil(nama, ke_ruang=True)` langsung membuka index `1` (ruang kerja).
3. **Level 3 (Ruang Kerja)**:
   - **Laporan Pengawasan (sudah dirapikan sesuai permintaan user)**:
     - Proyek baru (`_proyek_baru`) menjalankan wizard 3 langkah `DialogSetupPengawasan`:
       1) *Lokasi Simpan* (Nama Proyek, Folder Simpan, Format Dokumen `Excel/Word | Excel/Word + PDF | PDF Saja`, AI Lokal);
       2) *File Laporan Fisik* (`Satu Paket | Gabungan`, toggle `Pilih`, Realisasi, Segarkan/Hapus/+ Tambah File);
       3) *Data Kontrak Konsultan Pengawas*.
     - Proyek yang sudah dibuat (`_buka_dari_list_pengawasan`) **melewati wizard setup** dan langsung masuk ke ruang kerja tab `Buat Laporan`.
     - Header ruang kerja (`_bar_proyek`) ringkas: hanya tombol **`‹ Daftar Proyek`** + ikon + **Judul Proyek** (`lbl_proyek`).
     - Tab **`Buat Laporan`** hanya menampilkan kartu **`Pekerjaan yang Belum Dikerjakan (Berurutan)`** (tanpa checkbox item, tanpa checkbox gabung PDF lengkap, tanpa kartu ringkas referensi di bawah):
       - Keempat judul tahap dapat diklik langsung (`gaya="judul_klik"`):
         - `1. Laporan Mingguan ›` → `laporan("mingguan")`
         - `2. Laporan Bulanan (otomatis rekap mingguan) ›` → `laporan("bulanan")`
         - `3. Laporan Akhir (otomatis setelah semua minggu selesai) ›` → `laporan("akhir")`; tombol kanan **`PDF Lengkap ›`** untuk `laporan("lengkap")`
         - `4. Presentasi PPT (Mingguan & Bulanan) ›` → `_ppt_otomatis()` (buat semua PPT belum ada secara berurutan); tombol kanan **`PPT Mingguan ›`** & **`PPT Bulanan ›`** untuk pekerjaan tunggal.
       - Tombol **`▶ Kerjakan Berurutan Otomatis`** menjalankan seluruh tahap siap yang belum dikerjakan berurutan (`Mingguan` → `Bulanan` → `Laporan Akhir` → `PPT Mingguan` → `PPT Bulanan`).
     - Tab **`Data & Pengaturan Proyek`** berisi: `File Referensi (Laporan Fisik)`, `Output & Penyimpanan`, `Data Kontrak Konsultan Pengawas`, `Logo, Kop & Tanda Tangan`, `Ilustrasi & Peta Lokasi per Paket`, `Catatan Pengawas & Kendala`, dan `AI Lokal (Narasi PPT Opsional)` (bagian duplikat *Data Kontraktor Fisik* sudah dihapus).
   - **Estimasi RAB (`gui_estimasi.py`)**: dibungkus `QStackedWidget` (`0 = DashboardProyek`, `1 = Ruang Kerja 10 tab` lengkap tanpa menghapus fitur lama + tombol `‹ Daftar Proyek`).

### Backend & Perbaikan Penting
- **`buat_laporan.py`**:
  - `daftar_sheet_excel()`, `_salin_sheet_tersimpan()`, `_urutkan_sheet()`, dan `selesai_excel(..., lanjut=True)` (default lanjut; opsi CLI `--timpa` untuk menimpa) menjaga sheet lama `M (n)` / `B (n)` saat melanjutkan minggu/bulan baru pada 1 file Excel kumulatif yang sama (backup ke `_cadangan`).
  - Mode `--hanya-pdf` memakai workbook sementara agar file `.xlsx` kumulatif proyek tidak ikut terhapus.
- **`buat_ppt.py`**:
  - Penjagaan di `slide_kelompok()` dan `buat_satu()` bila `p["kelompok"]` kosong (`0 kelompok`), serta di `slide_kurva()` bila `d["minggu"]` kosong, agar `CategoryChartData` tidak melempar `ValueError: chart data contains no categories`.
- **`app_laporan.py`**: modul `gui.*` sudah didaftarkan untuk PyInstaller & `--cek`.

### Estimasi RAB & Modul Lain (ringkas)
- `estimasi_db.py`, `estimasi_hitung.py`, `estimasi_excel.py` memakai database `data\estimasi\database_ahsp.json` (AHSP/harga daerah tidak boleh masuk repo publik).
- `generate_fisik.py`, `laporan_lengkap.py`, `kurva_s.py`, `mingguan.py`, `bulanan.py`, `mc100.py`, `cco.py`, `realisasi.py`, `sampul.py`, `kantor.py`, `jadwal.py`, `pola_jadwal.py` menangani penyusunan paket Laporan Fisik dari RAB.

## Lingkungan & Uji (Windows)
- Environment Python proyek aktif berada di venv scratch (`civil_venv\Scripts\python.exe` / `pythonw.exe`).
- Perintah uji cepat:
  - `python -m py_compile <file>`
  - `python scripts/cek_privasi.py` (wajib `"cek privasi: bersih"`)
  - `python scripts/app_laporan.py --cek` dan `--uji`
  - Uji UI Qt di Windows: skrip uji widget PySide6 + tangkapan layar `widget.grab().save(...)`.

## Status terakhir & langkah berikutnya (untuk Claude Code)
- **Git**: perombakan Qt + perbaikan Laporan Pengawasan + Laporan Fisik tahap 1-2 sudah di-commit & push ke
  `ccr-4a35d140-4cjspa` (belum build exe).
- **Laporan Fisik = data proyek jadi sumber utama, Excel hanya output** (keputusan pengguna):
  - `scripts/data_fisik.py`: `data_laporan.json` di `data\proyek_fisik\<id>\` (kontrak, RAB hasil scan, jadwal
    porsi per minggu, volume "dalam minggu ini" per item per minggu, status edit/excel) + `riwayat/`, `sumber/`
    (salinan RAB), `riwayat_excel/`. CLI: `impor` (dari Excel), `bangun` (bangun ulang Excel lewat
    `laporan_berantai`), `excel` (tulis sel Mingguan yang berubah + perbarui Bulanan & MC-100), `ringkas`.
  - Opsi pendukung: `laporan_lengkap --rab-json`, `kurva_s --porsi`, `mingguan --isi data --volume`.
  - `scripts/gui/panel_fisik.py`: `BarDataFisik` (Ambil dari Excel / Simpan ke Excel / Bangun Ulang),
    `PanelMingguan` (editor, simpan otomatis), `PanelKurva`. Simpan ke Excel lewat tombol; Excel satu arah +
    impor manual.
  - `scripts/gui/editor_fisik.py` (tahap 3): `PanelKontrak`, `PanelRAB`, `PanelJadwal`, `WizardProyekFisik`
    (+ Buat Proyek: scan RAB -> kontrak -> output -> `data_fisik.proyek_dari_rab`). Edit RAB/jadwal/kontrak ->
    `status.struktur` -> perlu Bangun Ulang (`df.perlu_bangun`).
  - Tahap 4: `PanelCCO` (data['cco'] = {ke, mulai, baris format cco.py}), `cco.py --cco-data` (`terapkan_simpan`),
    impor sheet CCO (`df.baca_cco_excel`), sisip/hapus baris RAB (`df.sisip_rab`/`hapus_rab`).
- **Sisa / ide lanjutan**: editor Mingguan sesudah addendum masih memakai volume & bobot kontrak awal (Excel
  Mingguan Add memakai CCO) -> editor sadar-addendum; uji di exe Windows pengguna.
- Lalu: peninjauan alur Estimasi RAB bila diminta; build `build-exe.yml` hanya bila diminta.
