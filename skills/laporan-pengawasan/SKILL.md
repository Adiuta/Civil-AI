---
name: laporan-pengawasan
description: Membuat laporan konsultan pengawas lengkap dari laporan fisik kontraktor — folder "LAPORAN PENGAWASAN" berisi Excel mingguan/bulanan + kurva S, Word (Cover, Laporan Akhir, Break, Belakang), satu PDF gabungan, dan PRESENTASI PowerPoint mingguan atau bulanan. Template Excel/Word sudah dibawa skill ini. Pakai saat pengguna minta "buat laporan pengawasan", "laporan akhir pengawasan", "laporan mingguan/bulanan konsultan", "booklet progres", "isi template laporan", "generate folder LAPORAN PENGAWASAN", "buat PPT/presentasi minggu ke-N", "presentasi bulanan", atau "slide progres untuk rapat".
---

# Laporan Pengawasan

Skill ini punya dua keluaran yang memakai **data dan aturan hitung yang sama**:

| Perintah | Hasil | Butuh |
|---|---|---|
| `scripts/buat_laporan.py` | Excel (TS, B (n), M (n)), Word, PDF gabungan | Windows + Microsoft Excel & Word |
| `scripts/buat_ppt.py` | Presentasi `.pptx` mingguan / bulanan | Python saja (tanpa Office) |

Pengguna awam bisa klik **`Buka GUI.bat`** (Tkinter). Isinya tiga tab:

1. **Data kontrak & logo:** isian kontrak konsultan pengawas (Pemberi Tugas, Pekerjaan, Lokasi, Tahun, Konsultan, No/Tanggal/Nilai SPK, No. SPMK), logo perusahaan, logo/kop OPD, tanda tangan + stempel (dengan pratinjau), catatan default dan kendala. Bisa impor dari file `DATA KONTRAK PENGAWASAN.txt` lama.
2. **Laporan fisik:** folder `DATA FISIK` (satu subfolder per paket: Excel laporan fisik, `1_denah`/`2_tampak`/`3_potongan`/`peta_lokasi`, `dokumentasi/minggu_N`) + tabel kelengkapan per paket; folder output (kosong = `LAPORAN PENGAWASAN` di sebelah `DATA FISIK`).
3. **AI & periode:** model AI lokal (qwen3:4b-instruct / qwen3:8b / tanpa AI), status Ollama, unduh model, paket, minggu/bulan.

Enam tombol output selalu tampil di bawah: **Laporan Mingguan**, **Laporan Bulanan**, **Laporan Akhir**, **PPT Mingguan**, **PPT Bulanan**, **Laporan Lengkap**. Paket dipilih dengan mencentang baris di tabel tab 2 (boleh beberapa); periode diketik di tab 3 (`7`, `5-7`, `1,3,5`, `terakhir`, `semua`). Template Word/Excel selalu bawaan app.
Isian GUI disimpan per **proyek** di `%APPDATA%\laporan-pengawasan\data\proyek\<proyek>\` (`proyek.json`, form kontrak, konfigurasi) dan folder itu diberikan ke script lewat `--data-app`, yang menang atas file di folder proyek maupun bawaan skill. Logo, tanda tangan, ilustrasi, peta & foto tidak disalin: `proyek.json` hanya menyimpan path file aslinya (`logo`, `gambar`), dibaca script lewat `muat_rujukan`. Alternatif berbasis teks: `jalankan.bat`.

## Isi skill

```
laporan-pengawasan/
├── SKILL.md
├── Buka GUI.bat              <- GUI (Tkinter): pilih folder, model AI, periode, tombol aksi
├── jalankan.bat              <- menu teks: laporan lengkap / PPT mingguan / PPT bulanan
├── setup_ai_lokal.bat        <- pasang Ollama + model, simpan log uji
├── PANDUAN-AI-LOKAL.md       <- pasang Ollama + model untuk narasi offline
├── requirements.txt
├── DATA KONTRAK PENGAWASAN.txt   <- form kontrak konsultan (dipakai semua proyek, kecuali proyek punya sendiri)
├── konfigurasi_laporan.json      <- catatan mingguan/bulanan, kendala, kota, dll.
├── template/                 <- template BAWAAN (dipakai jika proyek tidak punya folder template/)
│   ├── TEMPLATE COVER.docx, TEMPLATE LAPORAN AKHIR.docx, TEMPLATE BELAKANG.docx, TEMPLATE BREAK.docx
│   ├── Laporan Pengawasan.xlsm (sheet Database, TS, M (1)) + Laporan Pengawasan.xlsx
│   └── (opsional) TEMPLATE PRESENTASI.pptx  <- master slide kantor; jika ada, dipakai buat_ppt.py
├── src/                      <- logo_perusahaan.png, logo_opd.png, tanda tangan direktur.png (tanda tangan tidak disimpan di git)
└── scripts/
    ├── buat_laporan.py       <- Excel + Word + PDF (Windows/Office)
    ├── buat_ppt.py           <- PowerPoint mingguan/bulanan
    ├── gui_laporan.py        <- GUI; menjalankan dua script di atas
    └── ai_lokal.py           <- penghubung Ollama / LM Studio (narasi saja, angka dicek)
```

**Dari folder proyek cukup laporan fisik** (Excel, gambar paket, foto dokumentasi). Argumen pertama kedua script boleh berupa folder `DATA FISIK`, folder proyek yang berisi `DATA FISIK/`, atau satu folder paket (`lokasi_data()`). Data kontrak, konfigurasi dan `src/` (logo, tanda tangan) dicari berurutan: `--data-app` (dari GUI) → folder proyek → folder skill (`cari_file_data()`, `folder_template_src()`). Template: `--template` → `<proyek>/template` → bawaan skill. Hasil default: `<folder induk DATA FISIK>/LAPORAN PENGAWASAN/`. Saat mencari paket, subfolder bernama `LAPORAN PENGAWASAN`, `PRESENTASI`, `template`, `src` dilewati.

## Struktur folder proyek (minimal: hanya DATA FISIK)

```
<folder proyek>/
├── DATA FISIK/                    <- laporan fisik kontraktor
│   ├── PAKET A/            <- satu subfolder per lokasi/paket fisik
│   │   ├── LAPORAN FISIK.xlsx     (nama file .xlsx bebas)
│   │   ├── 1_denah.png, 2_tampak.png, 3_potongan.png, peta_lokasi.png
│   │   └── dokumentasi/minggu_1/ … minggu_N/   (maks. 4 foto per minggu)
│   └── PASAR MENANGA/
│       └── LAP. FIS. PASAR RAKYAT MENANGA FIX.xlsx
│   (tanpa subfolder: file .xlsx langsung di DATA FISIK/ dipakai sebagai 1 paket)
├── (opsional) template/, src/, DATA KONTRAK PENGAWASAN.txt, konfigurasi_laporan.json
│              <- hanya bila proyek ini butuh berbeda dari bawaan app
└── LAPORAN PENGAWASAN/            <- HASIL (dibuat otomatis)
```

- Urutan paket = urutan nama subfolder. Awalan `a. `, `b. `, `1. ` boleh dipakai untuk mengatur urutan dan tidak ikut ditulis.
- Gambar dicari di folder paket dulu, lalu di `src/`.
- Jika folder `DATA FISIK` tidak ada, dipakai `<proyek>/LAPORAN FISIK.xlsx` (cara lama).

## A. Laporan Excel / Word / PDF

1. **Prasyarat:** Windows + Microsoft Excel & Word, Python dengan `openpyxl`, `python-docx`, `pywin32`, `pymupdf`, `pillow` (`pip install --user -r requirements.txt`).
2. **Tutup file hasil sebelumnya** yang masih terbuka di Excel/Word.
3. **Jalankan:**
   ```bash
   python "<skill>/scripts/buat_laporan.py" "<folder proyek>"
   ```
   - `--jenis` (default `lengkap`):
     | jenis | hasil PDF di folder output | dibuat |
     |---|---|---|
     | `lengkap` | `LAPORAN PENGAWASAN.pdf` (urutan di bawah) | Excel + Word |
     | `mingguan --minggu 5-7` | `LAPORAN MINGGUAN ke-V s.d. VII.pdf` = sheet `M (5..7)` tiap paket terpilih | Excel |
     | `bulanan --bulan 2` | `LAPORAN BULANAN ke-II.pdf` = sheet `B (2)` tiap paket terpilih | Excel |
     | `akhir` | `LAPORAN AKHIR.pdf` = Cover + Laporan Akhir + Belakang (isi menyebut paket terpilih) | Word |
     Periode: `7`, `VII`, `5-7`, `1,3,5`, `terakhir`, `semua` (`pilih_periode()`). Paket yang belum punya periode itu dilewati dengan peringatan. Bila hanya 1 paket dari beberapa, nama paket ditambahkan ke nama PDF. Excel per paket tetap dibuat lengkap (sheet TS membaca semua `M (n)`); hanya sheet terpilih yang diekspor ke PDF (`selesai_excel(..., lembar=)`).
   - `--paket "<nama>"` (boleh diulang, sebagian nama): hanya paket itu (`saring_paket()`).
   - `--tanpa-pdf`: lewati PDF gabungan. `--output "<nama atau path lengkap>"`: folder hasil. `--template "<folder>"`: pakai folder template lain.
4. **Laporkan bagian PERINGATAN ke pengguna** (foto/gambar yang belum ada, dll.).
5. **Periksa PDF gabungan.** Render halaman ke PNG dengan pymupdf, lalu lihat: urutan bagian; halaman Break; TS, Bulanan terakhir dan Mingguan terakhir tiap paket; tabel di Laporan Akhir. Pastikan tidak ada `#REF!` atau angka 0 di tempat data. `#N/A` di TS untuk minggu setelah pekerjaan selesai memang disengaja template (tampil kosong saat dicetak).

### Urutan PDF gabungan (LAPORAN PENGAWASAN.pdf)

1. Cover
2. Laporan Akhir
3. Break **LAMPIRAN**
4. Untuk setiap paket fisik: Break **nama paket** (hanya bila memakai subfolder paket); Laporan Mingguan **TS** (kurva S; paket ber-addendum punya `TS` = jadwal kontrak dan `TS Add` = jadwal addendum); **Laporan Bulanan** `B (1..)`; **Laporan Mingguan** `M (1..selesai)`
5. Belakang (halaman kosong di template dibuang)

### Hasil (folder LAPORAN PENGAWASAN)

| File | Isi |
|---|---|
| `LAPORAN PENGAWASAN.pdf` | PDF gabungan sesuai urutan di atas |
| `COVER.docx`, `LAPORAN AKHIR.docx`, `BELAKANG.docx` | Word yang bisa diedit |
| `BREAK - LAMPIRAN.docx`, `BREAK - <paket>.docx` | Satu halaman pembatas per label |
| `<PAKET>/Laporan Pengawasan - <PAKET>.xlsm` / `.xlsx` | Excel per paket: Database, TS, `B (n)`, `M (n)`. Untuk 1 paket subfoldernya `LAPORAN MINGGUAN DAN BULANAN/`. |
| `PRESENTASI/Presentasi Mingguan ke-<N>.pptx` | dari bagian B |

## B. Presentasi mingguan / bulanan (PowerPoint)

Buat **hanya bila diminta**, untuk periode yang diminta pengguna.

```bash
python "<skill>/scripts/buat_ppt.py" "<folder proyek>" --daftar              # minggu/bulan yang tersedia
python "<skill>/scripts/buat_ppt.py" "<folder proyek>" --mingguan 7
python "<skill>/scripts/buat_ppt.py" "<folder proyek>" --mingguan terakhir
python "<skill>/scripts/buat_ppt.py" "<folder proyek>" --mingguan 5-7          # 3 file: ke-V, ke-VI, ke-VII
python "<skill>/scripts/buat_ppt.py" "<folder proyek>" --bulanan 2 --paket "PAKET A" --paket "PAKET B"
python "<skill>/scripts/buat_ppt.py" "<folder proyek>" --mingguan 7 --ai ollama --model qwen3:4b-instruct
```

- `--template "<folder>"`: folder template lain (untuk `TEMPLATE PRESENTASI.pptx`). `--output`: folder hasil PPT.
- Periode: `7` / `VII`, rentang `5-7`, daftar `1,3,5`, `terakhir`, `semua` (sampai minggu/bulan realisasi terakhir). Satu file PPT per periode. `--paket` boleh diulang (default semua paket dalam satu file).
- Hasil: `<proyek>/LAPORAN PENGAWASAN/PRESENTASI/Presentasi Mingguan ke-VII.pptx` (`--output` untuk folder lain).
- Isi slide: Cover (kop OPD + logo konsultan) → Ringkasan semua paket (bila >1 paket) → per paket: Informasi paket + peta, Progres (rencana/realisasi/deviasi/progres periode/waktu + uraian), **Kurva S** (chart PowerPoint asli, bisa diedit; paket ber-addendum menampilkan garis kontrak awal dan addendum), Progres per kelompok (tabel + grafik), Kegiatan & catatan pengawas, Dokumentasi (maks. 4 foto) → Kesimpulan & tindak lanjut.
- **Angka di PPT = angka di sheet M (n) / B (n)** (memakai `hitung()`, `jadwal_untuk()` dan aturan bulanan yang sama). Contoh teruji: M (7) rencana 24,090 / realisasi 65,462 / deviasi +41,372; B (2) 41,590 / 92,416, rencana Bulan III 95,811.
- Minggu/bulan setelah paket selesai: slide menampilkan kondisi akhir 100% dan kalimat "telah selesai pada Minggu ke-…".
- Jika `template/TEMPLATE PRESENTASI.pptx` ada, master slide-nya dipakai (layout "Blank").
- Setelah membuat, **render ke PNG** (LibreOffice `soffice --headless --convert-to pdf`, lalu pdftoppm/pymupdf) dan periksa: teks tidak keluar kotak, kurva S benar, foto tidak terpotong. Laporkan peringatan (mis. foto belum ada).

### Narasi & AI lokal

- Default (`--ai tanpa`): uraian memakai **kalimat baku** dari angka. Sudah layak presentasi, tanpa AI.
- `--ai ollama` / `--ai lmstudio`: AI lokal menulis ulang uraian & kesimpulan agar lebih luwes. **AI tidak menghitung apa pun.** `ai_lokal.py` memeriksa setiap angka di jawaban AI; jika ada angka di luar data, atau AI tidak bisa dihubungi, otomatis kembali ke kalimat baku dan dicatat di peringatan. Slide berisi narasi AI diberi catatan kecil "narasi disusun AI lokal — periksa sebelum dipresentasikan".
- Pasang & uji AI lokal: lihat `PANDUAN-AI-LOKAL.md` (`python scripts/ai_lokal.py ollama qwen3:4b-instruct`).

## Asal data per paket (laporan fisik kontraktor)

- **Database:** pekerjaan fisik, lokasi, SPK, nilai, waktu, kontraktor dan timnya, konsultan dan timnya, OPD, jadwal minggu dan bulan.
- **Jadwal rencana**, urutan pilihan: `SC add` / `TS add` (**re-schedule setelah addendum/CCO**), lalu `TS`, lalu `SC`. Rencana per minggu dijumlah per kelompok romawi. **Bobot kelompok diambil dari jadwal ini, bukan dari RAB**, supaya ikut addendum.
- **Paket ber-addendum** (ada sheet `SC add`/`TS add` dan sheet `Mingguan Add`):
  - Minggu sebelum minggu addendum pertama memakai **jadwal kontrak awal** (`TS`/`SC`): bobot kelompok, rencana, dan rencana minggu berikutnya.
  - Mulai minggu addendum pertama sampai selesai memakai **jadwal addendum**.
  - Batasnya = minggu terkecil di sheet `Mingguan Add` (`jadwal_untuk()`). Contoh Menanga: minggu I–VI kontrak, VII–XIV addendum.
  - Laporan bulanan memakai jadwal yang berlaku pada minggu realisasi terakhir di bulan itu.
  - **Dua kurva S** (`isi_ts`): `TS` = "REALISASI PELAKSANAAN - JADWAL AWAL (KONTRAK)" (realisasi hanya sampai minggu sebelum addendum); `TS Add` = "REALISASI PELAKSANAAN - JADWAL ADDENDUM" (sampai selesai), dibuat dengan menyalin template TS sebelum diisi. Paket tanpa addendum: 1 TS dengan judul template. Laporan Akhir memakai jadwal addendum (final).
- **Realisasi mingguan:** gabungan semua sheet yang namanya diawali `Mingguan` (mis. `Mingguan` = minggu I–VI, `Mingguan Add` = VII–XIV). Kolom disusun menurut **nomor minggu di judul kolom** ("MINGGU VII"), bukan urutan kolom.
- **Tabel bobot item di Laporan Akhir:** dari sheet jadwal yang sama, kolom "BOBOT". Jika ada sub-kolom "ADD. I/II", dipakai yang paling kanan. Item berbobot "-" (dihapus di addendum) dilewati, nomor item diurutkan ulang. RAB hanya cadangan.
- **Minggu selesai** = minggu pertama dengan realisasi ≥ 100%. Deviasi = realisasi − rencana kumulatif di minggu itu.

## Laporan Bulanan (sheet B (n))

Rekap minggu-minggu dalam satu bulan (bulan dari Database, mis. Bulan I = 05–28 Jun). Format sama dengan mingguan, judul BULANAN dan "Bulan ke-".
- **Realisasi** = kumulatif minggu terakhir yang terealisasi di bulan itu.
- **Rencana** = kumulatif rencana minggu jadwal terakhir di bulan itu (sama dengan laporan bulanan di laporan fisik).
- **Rencana bulan berikutnya** = rencana kumulatif di akhir bulan berikutnya.
- **Pekerjaan yang diawasi** = gabungan item minggu-minggu di bulan itu. **Foto** bergiliran dari minggu-minggu di bulan itu, maks. 4.
- Hanya bulan yang punya minggu terealisasi yang dibuat.

## Dua nama pekerjaan

| Nama | Sumber | Dipakai di |
|---|---|---|
| **Pekerjaan fisik** | laporan fisik → Database, baris PEKERJAAN | Laporan Akhir: Kata Pengantar, kalimat SPK Bab I, "Dari aspek pengawasan Pekerjaan …", "Pelaksanaan Pekerjaan … berlokasi di …"; slide Informasi Paket |
| **Pekerjaan pengawasan** | `DATA KONTRAK PENGAWASAN.txt` → `Pekerjaan` | Cover, Informasi Umum mingguan/bulanan, Kesimpulan butir 1; cover PPT |

- Isian Cover (pekerjaan, nomor/tanggal/nilai SPK) selalu KAPITAL.
- Baris **Lokasi** di Informasi Umum: banyak paket → lokasi fisik paket itu; 1 paket → Lokasi dari form kontrak.
- **Setiap BAB di Laporan Akhir mulai di halaman baru** (`bab_halaman_baru()`).

## Form DATA KONTRAK PENGAWASAN.txt

Format `Label : isi`. Kolom: Pemberi Tugas, Pekerjaan, Lokasi, Tahun Anggaran, Konsultan Pengawas, No. SPK, Tanggal SPK (mis. `05 Juni 2026`), Nilai SPK (mis. `Rp 16.744.000`), No. SPMK.
- Baris lanjutan diawali spasi.
- Kosong: No/Nilai SPK dan SPMK tampil "-"; kolom lain diambil dari laporan fisik.
- Jika pengguna memberi data kontrak pengawasan baru di chat, tulis ke form ini (bukan ke JSON).

## konfigurasi_laporan.json

| Kunci | Fungsi |
|---|---|
| `kota` | Kota tempat tanda tangan ("<Kota>, September 2026"); juga isian **Kota** di form data kontrak. Kosong = kabupaten/kota dari lokasi kontrak, atau tanpa kota |
| `spk_di_dokumen` | `"konsultan"` (default bila No. SPK di form terisi): Cover memakai SPK & pekerjaan pengawasan, Bab I "SPK Konsultan Pengawas Nomor … untuk pengawasan Paket Pekerjaan". `"kontraktor"`: memakai SPK kontraktor. |
| `tanggal_laporan` | Tanggal laporan akhir (default: akhir kontrak) |
| `kendala` | Daftar kendala di Bab IV dan slide catatan/kesimpulan |
| `catatan_mingguan` | `"default"` atau `"3": "..."` per minggu (juga dipakai PPT) |
| `catatan_bulanan` | `"2": "..."` per bulan (default memakai catatan mingguan default) |
| `pekerjaan_diawasi` | Menimpa teks "Pekerjaan yang diawasi" per minggu (juga dipakai PPT) |
| `ganti_kop_cover` | `true`: kop di Cover/Break diganti `logo_opd.png` (kop bawaan template kosong). Logo konsultan di bawah Cover/Break diganti `logo_perusahaan.png` |

## Penting (buat_laporan.py)

- Template Word/Excel **tidak boleh berisi data kontrak nyata** (nama paket, dinas, kontraktor, konsultan, nama orang/NIP, nomor/nilai SPK, path/pembuat dokumen). Teks yang diganti script memakai penanda `[[PEKERJAAN]]`, `[[KONSULTAN]]`, `[[NO SPK]]`, dst. (kamus `TPL` di `scripts/buat_laporan.py`). Build exe menjalankan `scripts/cek_privasi.py` dan gagal bila ada temuan.
- **Halaman Break:** tiap label dibuat dari `TEMPLATE BREAK.docx` yang dipangkas jadi 1 halaman (`atur_break`). Label panjang dipecah maks. 2 baris dan hurufnya dikecilkan. Teks kotak diganti lewat range milik kotak teks itu (`TextFrame.TextRange…Duplicate`), bukan `doc.Range(start, end)`.
- **Kurva S harus tepat pada garis tabel** (`ratakan_kurva`): titik minggu 0 di garis kiri kolom Minggu I, titik minggu terakhir di garis kanan kolom minggu terakhir; 0% di garis bawah area tabel (bawah baris 22), 100% di garis atas (atas baris 11). Sumbu dimunculkan lalu disembunyikan, skala dikunci 0–100, `AxisBetweenCategories = False`, area plot ditempatkan ke kotak F11:<kolom akhir>22 di ruang tambatan. Label "100%" di T11 (rata atas), "0%" di T22 (rata bawah). Saat memeriksa, perbesar sudut kiri bawah dan kanan atas di PDF.
- Sheet `M (n)` harus bernama `M (1)`, `M (2)`, … karena TS!F27 membacanya lewat INDIRECT. Sheet bulanan bernama `B (n)`.
- Template TS hanya punya 11 baris kelompok dan 14 kolom minggu.
- **Gambar tidak boleh melewati garis border sel.** Kotak tiap slot di `KOTAK_SLOT`, jarak 4 pt dari border: logo C3:J10 & R3:Z10, ilustrasi K12:Q37, peta C39:J50, foto D55:O72, P55:Z72, D74:O92, P74:Z92. `rapikan_gambar()` mengukur batas di ruang tambatan (`batas_tambatan`) dan memeriksa `TopLeftCell`/`BottomRightCell`. Jangan hapus langkah ini.
- **Laporan Akhir banyak paket** (`isi_tabel_laporan_akhir`, `pasangan_paket`): Kata Pengantar dan Bab I 1.1 menyebut semua paket ("a) <pekerjaan> yang dilaksanakan oleh Penyedia <CV>; b) …"); "Dari aspek pengawasan seluruh paket pekerjaan fisik (A dan B), …"; 1.2 berisi judul "a. <Paket>" + kalimat lokasi + tabel bobot per paket (tidak terbelah halaman); tabel personil: tim konsultan sekali, lalu tim kontraktor tiap paket; 4.1 Evaluasi dan Kesimpulan butir 2 per paket. Dengan 1 paket, isinya sama seperti template.
- **Kalimat progres** (`kalimat_progres`): "selesai lebih cepat dari target durasi kontrak" hanya jika minggu selesai < minggu terakhir jadwal; selain itu "selesai dalam durasi kontrak". Deviasi ditulis positif, negatif, atau "tanpa deviasi terhadap rencana".
- **Kata Pengantar wajib 1 halaman** bersama tanda tangannya (`muatkan_kata_pengantar()`).
- Jangan ubah file di `template/`. Script selalu bekerja pada salinan.
- `buat_laporan.py` mengimpor pywin32 secara opsional, supaya fungsi baca datanya bisa dipakai `buat_ppt.py` di komputer tanpa Office. Jangan jadikan import win32com wajib lagi.
