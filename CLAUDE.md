# Catatan lanjutan — Civil AI Workspace

Dokumen ini adalah "memori" proyek untuk sesi/chat baru. Baca dulu sebelum mengubah kode.

## Pengguna & cara kerja
- Pengguna: insinyur sipil Indonesia (konsultan pengawas). **Balas dalam Bahasa Indonesia**, ringkas, praktis.
- Siklus standar tiap permintaan:
  1. implementasi → 2. uji (python3.12 + xvfb untuk GUI, LibreOffice untuk Excel/PDF) → 3. update
     `skills/laporan-pengawasan/CHANGELOG.md` (bagian `v2-beta`) → 4. commit → 5. push ke branch
     `ccr-4a35d140-4cjspa` → 6. jalankan workflow `build-exe.yml` (workflow_dispatch, ref branch tsb) → 7. pantau
     `gh api repos/adiuta/civil-ai/actions/workflows/build-exe.yml/runs?per_page=1` → 8. laporkan nomor build.
- Bila pengguna bilang "keep dulu / jangan build": commit & push boleh, **jangan** jalankan build sampai diminta.
- Tanya dulu sebelum keputusan besar; jangan buat PR kecuali diminta.

## Aturan tetap (wajib)
- Push hanya ke branch `ccr-4a35d140-4cjspa`.
- Akhir pesan commit:
  ```
  Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>
  Claude-Session: https://claude.ai/code/session_011keWdhvDyub4QRr4b1H43Z
  ```
  (sesi baru: pakai trailer yang diberikan sistem di sesi itu). Jangan tulis ID model di commit/kode.
- Judul commit **netral** (masuk ke `versi.json` publik): tanpa nama proyek, dinas, kontraktor, orang.
- **Privasi** (permintaan pengguna): "jangan bagikan ke siapapun termasuk ke Anthropic". Tidak boleh ada nama
  pekerjaan, dinas, kontraktor, konsultan (data kontrak) di bank data / template Excel / Word / file bawaan.
  `scripts/cek_privasi.py` jalan di CI sebelum build (build gagal bila ada temuan).
- Jangan commit: tanda tangan (`src/tanda tangan*`), DATA KONTRAK terisi, file sampel laporan pengguna, file ESTIMA.
- Jangan ubah file Google Drive pengguna tanpa izin. File sampel hanya di scratchpad, tidak ke git.
- Pengumpulan data/learning hanya **opt-in** (pengiriman diam-diam ditolak).
- Email/identitas pengguna jangan dimasukkan ke file atau layanan luar.

## Struktur
`skills/laporan-pengawasan/` — aplikasi Windows "Civil AI Workspace" (Python + Tkinter/CustomTkinter, exe via
PyInstaller di GitHub Actions). `VERSION` = `2-beta`. Data pengguna di `%APPDATA%\laporan-pengawasan\`
(`gui.json` = konfigurasi umum, `data\` = data aplikasi).

Menu sidebar (`scripts/gui_laporan.py`, kelas `App`, `NAV`): Dashboard · Laporan Pengawasan · Laporan Fisik ·
Estimasi RAB.

### Laporan Fisik (dari RAB kontraktor)
`generate_fisik.py`, `laporan_lengkap.py` (MC-0, bobot total tepat 100), `kurva_s.py`, `mingguan.py`, `bulanan.py`,
`mc100.py`, `cco.py`, `realisasi.py`, `sampul.py`, `kantor.py` (abstraksi Excel COM `KantorExcel` / LibreOffice UNO
`KantorLibre`), `jadwal.py` (penyusun time schedule: kurva S simetris mingguan 1,2,3..puncak..3,2,1;
`susun()`), `pola_jadwal.py` (bank pola dari laporan sampel → `template/bank_pola_jadwal.json`, hanya statistik
gabungan anonim). Penamaan hasil: `<jenis> <nama folder>` (mis. "MC0 <nama folder>", "Laporan Fisik …").

### Laporan Pengawasan (dari laporan fisik)
`buat_laporan.py` (Excel/Word/PDF; kerja di folder temp lokal lalu disalin — perbaikan "Document not saved" di
Google Drive), `buat_ppt.py`, `ai_lokal.py` (Ollama, narasi opsional). Format: Excel / Excel+PDF / PDF + folder
"Simpan di". Sheet laporan hanya periode terpilih + TS/Database; foto 4 slot (1 kiri atas … 4 kanan bawah).
**Proyek**: `data\proyek\<id>\proyek.json` + form kontrak + konfigurasi. Logo, tanda tangan, ilustrasi, peta, foto
**tidak pernah disalin** — hanya path aslinya (`logo`, `gambar` di proyek.json), dibaca script lewat
`bl.muat_rujukan(data_app)` / `RUJUKAN` (folder maya `folder_paket`). Bar proyek: baru / buka / ganti nama / hapus.

### Estimasi RAB (versi desktop dari workbook estimasi berbayar milik pengguna — izin pemilik ada)
- `estimasi_db.py` — database AHSP (HARGA, ANALISA + DETAIL komponen) di `data\estimasi\database_ahsp.json`,
  diimpor dari Excel (tabel dikenali dari judul kolom), ekspor/template, `baca_proyek_excel()` (impor isian proyek
  dari workbook lama), editor: `simpan_analisa`, `hapus_analisa`, `kode_harga_baru`, `kode_analisa_baru`,
  `pertahankan_isian` (analisa/komponen `buatan` tetap ada saat impor ulang).
- `estimasi_hitung.py` — kelas `Estimasi(db, proyek)`: HSP = biaya langsung × (1+O&P) dibulatkan; RAB, REKAP, RAP
  (faktor upah/bahan/alat/lain, overhead, risiko, margin, status), KEBUTUHAN, analisa terpakai, JADWAL (otomatis /
  mulai-durasi), PROGRES, pemeriksaan. `rnd()` = ROUND Excel. Komponen `→kode` = rujukan analisa lain (dihitung).
  **Sudah diuji sama persis** dengan workbook acuan (skrip uji di scratchpad sesi lama: `uji_estimasi.py`).
- `estimasi_excel.py` — ekspor xlsx (DASHBOARD, RAB+terbilang, REKAP, ANALISA, RAP, KEBUTUHAN, JADWAL+kurva,
  PROGRES+kurva, kop & pengesahan) + `ke_pdf` (Excel COM di Windows, LibreOffice selain itu).
- `gui_estimasi.py` — `HalamanEstimasi` (bar proyek, tab Dashboard/Setting/RAB/Rekap/RAP/Kebutuhan/Analisa/Jadwal/
  Progres/Database), `EditorSel` (edit sel Treeview), `JendelaAnalisa`, `PilihHarga`, `KomponenBaru`.
  Proyek di `data\estimasi\proyek\<id>\proyek.json` (setting, rab, jadwal, progres, output, riwayat).
  Item ls (`+ Item ls`), harga manual, satuan bisa diubah.
- **Isi workbook estimasi (template, database analisa, merek/nama pembuat) TIDAK boleh masuk repo/rilis**
  (lembar lisensinya melarang penyebaran). Database hanya diimpor pengguna sendiri ke AppData.

### Lain-lain
- `app_laporan.py` — entry exe; `--cek` (uji impor modul bundel), `--uji` (uji mandiri). Modul baru wajib
  ditambahkan ke daftar import & daftar `cek()` di sini agar ikut terbundel.
- `ui.py` — komponen CustomTkinter bergaya ttk (`Kartu`, `Notebook`, `Jendela`, `Treeview`, gaya
  `Besar.Treeview`).
- `pembaru.py` — cek update dari GitHub Releases.

## Pengujian (di container Linux)
- GUI: `xvfb-run -a -s "-screen 0 1400x900x24" python3.12 <skrip uji>` dengan `HOME`/`APPDATA` diarahkan ke folder
  sementara; screenshot `import -window root out.png`. (python3 sistem tidak punya tkinter; pakai python3.12.)
- Recalc Excel via LibreOffice: profil dengan `OOXMLRecalcMode=0` lalu `soffice --headless --convert-to xlsx`.
- `python3.12 scripts/app_laporan.py --uji` dan `--cek`; `python3 scripts/cek_privasi.py`.
- Excel/Word COM (Windows) tidak bisa diuji di sini — minta pengguna mencoba.

## Status terakhir
- Build terakhir: **#93** (sukses) — commit `de58403` "Estimasi RAB: editor analisa & harga, item lump sum, satuan
  bisa diubah".
- Harga per daerah sudah ada (commit "Estimasi RAB: harga per daerah dan harga khusus proyek"): `db["daerah"]
  = {nama: {kode: harga}}`, setting proyek `daerah`, proyek.json `harga` (khusus proyek); `edb.peta_harga()`,
  `Estimasi.harga_komp/sumber_harga`; GUI: `HalamanEstimasi.lapis`, `set_harga`, `harga_id` (ribuan).
- Tertunda / ide lanjutan:
  - Ganti kode analisa hanya memperbarui proyek yang sedang dibuka.
  - Uji di Windows: ekspor PDF Estimasi via Excel, dialog editor analisa.
  - Task lama: "Gabung ke file — rujukan diarahkan ke Database file tujuan (Excel ChangeLink, LibreOffice)".
