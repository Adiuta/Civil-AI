# Catatan versi — Laporan Pengawasan

Nomor versi ada di file `VERSION`. Tiap versi punya rilis di halaman **Releases** GitHub
(`laporan-pengawasan-v<VERSION>`) berisi `Civil AI Workspace.exe` (di halaman rilis bernama `Civil.AI.Workspace.exe` karena GitHub mengganti spasi dengan titik; plus salinan `LaporanPengawasan.exe` untuk pembaruan dari build ≤ 28).

- Versi final (mis. `1`, `2`) **dikunci**: kalau tag-nya sudah ada, workflow tidak menimpanya.
- Versi beta (mis. `2-beta`) diperbarui setiap push, untuk dicoba sebelum dijadikan final.


## Rollback ke versi sebelumnya

**Aplikasi (.exe):** buka Releases, pilih rilis versi lama (mis. *Laporan Pengawasan v1*), download
exe-nya, ganti exe yang sekarang. Data kontrak, logo dan pengaturan tetap aman karena
disimpan terpisah di `%APPDATA%\laporan-pengawasan\` (dipakai bersama oleh semua versi).

**Kode:** setiap versi final punya tag git.
```bash
git checkout laporan-pengawasan-v1          # lihat / jalankan kode v1
git checkout -b perbaikan-v1 laporan-pengawasan-v1   # lanjut kerja dari v1
```

## v2-beta (dalam pengembangan)

### Laporan Fisik: proyek baru langsung ke ruang kerja, format angka & uang
- **+ Buat Proyek** cukup mengisi nama, lalu langsung membuka **1 · Data Proyek › Data Kontrak** (wizard di awal
  dihapus). RAB diambil di tab **RAB › Ambil RAB dari File…** (pilih sheet, AHSP bawaan untuk item tanpa analisa;
  isian kontrak yang kosong terisi dari kop RAB; volume mingguan item yang sama dipertahankan bila RAB diganti).
  Jadwal tersusun otomatis begitu RAB ada dan Tanggal SPK & Waktu pelaksanaan terisi. Lokasi file Excel dipilih
  saat Excel pertama kali dibuat.
- **Isian uang** (Nilai SPK, Pagu, Harga Satuan RAB, Harga CCO): titik ribuan & koma desimal muncul otomatis saat
  mengetik (mis. ketik 42549108,41 → 42.549.108,41).
- **Tampilan angka**: volume 2 desimal (10,20), uang dengan pemisah ribuan 2 desimal (154.047,30), bobot 3
  desimal (4,099) di semua tabel (RAB, MC-0, Time Schedule, Mingguan, Harian, Bulanan, MC-100, CCO).
- **Time Schedule**: kolom Σ dihapus — hanya satu kolom Bobot (dibulatkan 3 desimal); bila jumlah porsi per minggu
  belum sama dengan bobot, sel Bobot merah (tooltip: jumlah porsi & selisih).
- Warna sel tabel (kolom edit, kuning, merah) ikut berganti saat tema Terang/Gelap diganti (sebelumnya warna tema
  lama tertinggal: sel gelap dengan teks gelap di tema Terang).

### Laporan Fisik: kop COVER berupa gambar & isian Satker di Data Kontrak
- Isian teks "Kop: pemerintah / dinas baris 1 / dinas baris 2 / alamat" diganti **input gambar kop** di tab
  Data Kontrak: Kop dinas · Kop kontraktor · Kop pengawas, masing-masing dengan **pratinjau gambar**, Pilih Gambar…
  & Hapus (dipindah dari tab Output Excel; hanya path gambar yang disimpan).
- Isian baru **Satker (Satuan Kerja / Dinas)** (grup "Satker & Pejabat", juga di wizard proyek baru): ditulis ke
  sheet Database (label SATKER, sel F7), dibaca kembali saat Ambil dari Excel, dan dikenali dari file data kontrak
  (SATKER / SATUAN KERJA / SKPD).
- Ambil dari Excel kini juga membaca blok data tambahan Database (kop teks, pagu, satker).

### Laporan Fisik: editor Laporan Harian di aplikasi
- Sub-tab **3 · Laporan Berkala › Harian** (urutan: Mingguan · Harian · Bulanan · Realisasi Pelaksanaan): pilih
  minggu & hari (‹ › pindah hari/minggu); tabel **Pekerjaan yang dilaksanakan** (uraian, volume, satuan),
  **Tenaga kerja** (jenis, jumlah), **Bahan didatangkan** (nama, jumlah, satuan), **Peralatan** (nama, jumlah,
  satuan) + **Cuaca** — semua sel bisa diedit, **+ Baris / Hapus Baris** tiap tabel.
- **Susun Harian dari Mingguan** (`data_fisik.py harian`): menghitung semua hari seperti Laporan Harian Excel
  (volume Mingguan dibagi ke hari kerja, tenaga AHSP, bahan drop H-1, alat, cuaca) tanpa menyimpan file, lalu
  disimpan ke data proyek; volume Mingguan disimpan ke Excel dulu bila perlu. Hari yang diedit ("diubah")
  dipertahankan; **Kembalikan Hari Ini ke Hasil Hitung** untuk membatalkan.
- Hari yang diedit dipakai apa adanya saat **Bangun Ulang** (`laporan_fisik --harian-data`) dan **Simpan ke
  Excel** (sheet Harian yang sudah ada ikut dibuat ulang bersama Bulanan & MC-100).
- Peringatan bila volume Mingguan berubah sesudah Laporan Harian disusun.

### Laporan Fisik: tab & kartu disusun menurut alur kerja
- Tab utama per tahap: **1 · Data Proyek** (Data Kontrak · RAB) → **2 · Perencanaan** (MC-0 · Time Schedule) →
  **3 · Laporan Berkala** (Mingguan · Bulanan · Realisasi Pelaksanaan) → **4 · Addendum (CCO)** →
  **5 · Penutup (MC-100)** → **6 · Output Excel**; sub-tab hanya di tahap yang berisi lebih dari satu laporan.
- **Kartu kepala proyek** hanya: ‹ Daftar Proyek · nama proyek · status Excel · **Simpan ke Excel**.
- **Tab Output Excel** mengumpulkan semua urusan file Excel: status & file, Ambil dari Excel / Simpan ke Excel /
  Bangun Ulang, Buka File Excel / Buka Folder, kop COVER, tahap yang dibuat & pengaturan Laporan Harian
  (dipindah dari tab Kontrak; tab Data Kontrak kini hanya isian kontrak).
- Proyek baru dari wizard langsung membuka Perencanaan › Time Schedule untuk memeriksa jadwal otomatis.

### Perbaikan UI Laporan Fisik: teks mode terang, grafik time schedule, blok tidak perlu
- **Teks tak terlihat di tema Terang** (Windows memakai mode gelap): aplikasi kini memaksa skema warna sesuai tema
  yang dipilih (Terang/Gelap/Sistem) dan memakai gaya Qt Fusion yang selalu mengikuti palet aplikasi; palet
  dilengkapi (tooltip, placeholder, teks nonaktif). Kotak centang tercentang kini bertanda ✓.
- **Grafik Time Schedule seperti sheet TS**: baris pekerjaan × minggu, batang bobot rencana per minggu (angka di
  dalam batang), kurva S kumulatif rencana di atasnya (sumbu 0–100 %), baris rencana per minggu & kumulatif.
- **Realisasi Pelaksanaan bentuknya sama dengan Time Schedule**, ditambah garis realisasi, baris realisasi
  kumulatif & deviasi (pengganti grafik garis biasa).
- Dihapus: tab "Lainnya" (menu lama), ikon & label "PROYEK FISIK" / "DATA PROYEK" di kartu kepala.
- **Tidak ada lagi blok kosong panjang di bawah tab yang pendek**: tinggi area tab mengikuti tab yang dibuka
  (berlaku juga di Laporan Pengawasan & Estimasi RAB).
- Tab Kontrak: kartu Kop & Pengaturan rata atas, isian masa pemeliharaan tanpa panah kecil; kolom minggu Time
  Schedule lebih lebar (angka 100,000 tidak terpotong).

### Laporan Fisik: tabel tiap laporan di aplikasi (MC-0, Time Schedule, Bulanan, MC-100)
- Segmen ruang kerja mengikuti alur laporan: **RAB · MC-0 · Time Schedule · Mingguan · Bulanan · Realisasi /
  Kurva S · MC-100 · CCO · Kontrak · Lainnya**.
- **MC-0**: tabel seperti sheet MC O (Kontrak vol/harga/jumlah · MC.O vol/jumlah · tambah · kurang · bobot +
  REAL COST / PPN / TOTAL / PEMBULATAN). **Volume MC.O (hasil ukur ulang) bisa diedit** (kuning = berbeda dari
  kontrak); bobot & jadwal ikut volume MC-0; bangun ulang menulis volume itu ke kolom MC.O. Ambil dari Excel ikut
  membaca volume MC.O yang berbeda.
- **Time Schedule**: kolom Volume & Sat ditambahkan (porsi bobot per minggu tetap diedit di sini).
- **Bulanan** (pilih bulan; bulan I = minggu 1–4) & **MC-100** (volume = realisasi s/d minggu terakhir): tabel
  lengkap seperti sheetnya, **hanya tampil** (turunan Laporan Mingguan, ikut berubah otomatis).
- Uraian / satuan / volume kontrak / harga tetap hanya diedit di tab RAB.
- Pembulatan total = ROUNDDOWN ke ratusan (sama dengan sheet).
- **Tampilan dirampingkan**: kartu "Tahap File" dihapus; status & tombol Data Proyek (Ambil dari Excel / Simpan ke
  Excel / Bangun Ulang) masuk ke kartu kepala proyek (tombol "Pilih File Excel…" yang dobel dihapus); baris
  ringkasan tiap tab (pilih minggu/bulan, rencana/realisasi/deviasi, total, tombol) tanpa kartu sendiri; grafik &
  tabel Realisasi / Kurva S dalam satu kartu.

### Laporan Fisik tahap 4: CCO / addendum dari data proyek, sisip / hapus baris RAB
- **Tab CCO / Addendum**: mulai CCO (tanggal berlaku, addendum ke-; minggu addendum ditampilkan), volume & harga
  CCO diketik per item (dihilangkan = 0), **Isi dari RAB Addendum…** (pilih sheet → item dicocokkan ke MC-0, item
  baru disisipkan), **+ Item Baru / + Judul Baru / Hapus Baris Baru**, ringkasan MC-0 · CCO · tambah · kurang ·
  selisih; **Hapus CCO**.
- **Bangun ulang dengan CCO**: sheet CCO dari isian tersimpan (`cco.py --cco-data`: volume/harga ditempel ke MC-0
  hasil bangun, item baru di posisinya), lalu Re-schedule (TS Add) & **Mingguan Add** memakai volume mingguan
  dari data proyek.
- **Ambil dari Excel** juga membaca sheet CCO (volume/harga MC-0 & CCO, item baru, tanggal berlaku, addendum ke-).
- **RAB / MC-0: + Sisip Baris** (item, sub-item, judul, grup) sesudah baris terpilih & **Hapus Baris**; bobot item
  lain dihitung ulang, jadwal & volume mingguan item lain tetap (item baru: isi porsinya di tab Jadwal).
- Laporan Mingguan: catatan bila minggu yang dibuka sudah masuk masa addendum.
- Isian angka di tabel mengikuti format Indonesia: `85.000` = delapan puluh lima ribu, `1,5` = satu koma lima.
- Diuji: bangun ulang dengan Laporan Harian (Breakdown Analisa, Harian M I–IV, noted) berhasil.

### Laporan Fisik tahap 3: RAB, jadwal & data kontrak diedit di aplikasi; proyek baru dari RAB
- **+ Buat Proyek = wizard 3 langkah**: (1) nama & scan RAB (pilih sheet, AHSP bawaan / file analisa), (2) data
  kontrak (terisi dari kop RAB, muat dari file kontrak, salin dari proyek aktif), (3) folder hasil & tahap laporan →
  langsung jadi data proyek (jadwal disusun otomatis) dan Excel dibuat. "Proyek Kosong" tetap ada.
- Segmen ruang kerja: Laporan Mingguan · Kurva S · **Jadwal** · **RAB / MC-0** · **Data Kontrak** · Laporan Lain
  (menu lama: per laporan + laporan lengkap dari RAB).
- **Jadwal**: tabel bobot rencana per minggu tiap item (diketik), Σ per baris dicek terhadap bobot (merah bila
  belum pas), baris rencana per minggu & kumulatif, **Susun Ulang Otomatis**.
- **RAB / MC-0**: no, uraian, satuan, volume, harga satuan diketik di tabel; jumlah, real cost, total + PPN & bobot
  dihitung ulang; bobot & porsi jadwal ikut (volume mingguan tetap); baris KUNING tetap ditandai.
- **Data Kontrak**: semua isian kontrak, kop COVER (path gambar saja), tahap yang dibuat, masa pemeliharaan,
  pengaturan Harian. Tanggal SPK / waktu berubah → minggu jadwal ikut, ditawari susun ulang jadwal.
- Perubahan RAB / jadwal / kontrak / kop ditandai **"Perlu bangun ulang Excel"**; tombol Simpan ke Excel lalu
  menawarkan Bangun Ulang ke file yang sama (file lama dicadangkan).
- Diuji: proyek dari RAB (waktu diubah 21 → 35 hari, volume diubah) dibangun ke Excel lalu diimpor lagi = rencana,
  bobot & porsi jadwal sama persis dengan aplikasi.
- Perbaikan tabel: warna latar sel (penanda kuning RAB, kolom yang bisa diedit) kini tampil di semua tabel Qt.

### Laporan Fisik tahap 2: Laporan Mingguan dipratinjau & diedit di aplikasi
- **Ruang kerja proyek fisik** kini berisi kartu **Data Proyek** (status: belum ada / Excel sesuai / belum disimpan
  ke Excel) dengan tombol **Ambil dari Excel…**, **Simpan ke Excel**, **Bangun Ulang Excel…**, dan segmen baru
  **Laporan Mingguan** · **Kurva S** · Buat dari RAB (dulu "Laporan Lengkap") · Per Laporan.
- **Editor Laporan Mingguan**: pilih minggu (‹ ›), tabel seperti sheet Mingguan (volume, bobot, s/d minggu lalu,
  **dalam minggu ini** = diketik langsung, s/d minggu ini, % pekerjaan, % thd bobot); Rencana / Realisasi / Deviasi
  langsung dihitung; item melebihi volume kontrak ditandai merah; tombol **Isi Sesuai Rencana** dan **Kosongkan
  Minggu Ini**. Tersimpan otomatis ke data proyek (cadangan riwayat tiap 10 menit).
- **Kurva S**: grafik rencana vs realisasi + tabel per minggu (rencana / realisasi per minggu & kumulatif, deviasi).
- **Simpan ke Excel** (`data_fisik.py excel`): hanya sel "dalam minggu ini" yang berubah ditulis ke sheet
  Mingguan (Excel dicadangkan dulu), lalu Bulanan & MC-100 diperbarui; Real Pel ikut lewat rumus. Susunan item
  berbeda → diarahkan ke Bangun Ulang. Diuji: realisasi di Excel = hitungan aplikasi.
- **Lanjut dari File Excel…** / **Pilih File Excel…** langsung mengambil data dari file itu; laporan yang dibuat
  dari menu lama (Buat dari RAB / Per Laporan) otomatis memperbarui data proyek (ditanya dulu bila ada perubahan
  aplikasi yang belum disimpan ke Excel).
- Perbaikan grafik kurva (QPainter): garis seri tidak lagi terisi warna.

### Laporan Fisik tahap 1: data proyek jadi sumber utama, Excel hanya output
- **`data_fisik.py` (baru)**: data laporan fisik disimpan di folder proyek (`data_laporan.json`): data kontrak,
  RAB hasil scan (lengkap dengan status analisa), jadwal (porsi bobot per minggu tiap item), volume "dalam minggu
  ini" tiap item per minggu, tahap laporan, file output. Tiap simpan versi lama dicadangkan ke `riwayat/`
  (30 terakhir); salinan sumber RAB di `sumber/`.
- **Impor dari Excel laporan fisik lama** (`data_fisik.py impor`): RAB, Database, TS, Mingguan dibaca menjadi data
  proyek. Diuji: rencana & realisasi kumulatif sama persis dengan Excel.
- **Bangun ulang Excel dari data proyek** (`data_fisik.py bangun`): MC-0 → Kurva S → Mingguan → Realisasi
  Pelaksanaan → Bulanan → Harian → MC-100 lewat `laporan_berantai`, tanpa file RAB/Excel asli. File lama
  dicadangkan ke `riwayat_excel/` (5 terakhir). Diuji: hasil bangun ulang diimpor lagi = identik (struktur,
  porsi jadwal, volume mingguan, kontrak, RAB).
- Opsi baru: `laporan_lengkap --rab-json`, `kurva_s --porsi`, `mingguan --isi data --volume`; `laporan_berantai`
  menerima `rab_json` / `porsi` / `volume`. MC-0 tetap jadi walau sumber RAB tidak ada (format baris & BACKUP
  MC-0 dilewati).
- Hitungan untuk editor/pratinjau di aplikasi (tahap 2): `minggu()` (s/d lalu, ini, s/d ini, %, thd bobot,
  rencana/realisasi/deviasi), `rencana()`, `realisasi_kumulatif()`, `set_volume()`.

### Laporan Pengawasan: sumber laporan fisik versi baru & output tanpa subfolder
- **Uraian Progres Report tidak lagi kosong**: kelompok pekerjaan bernomor huruf (A, B, C, … — format laporan
  fisik hasil aplikasi) sekarang dikenali, selain Romawi (I, II, …). Berlaku untuk TS, Progres Report mingguan &
  bulanan, realisasi per kelompok, dan tabel bobot Laporan Akhir. Sub-kelompok `A.1` juga dikenali.
- **BAB III 3.1 Mobilisasi Personil Konsultan Supervisi hanya berisi personil konsultan** (Team Leader,
  Inspector); personil kontraktor tidak lagi ikut. Waktu mobilisasi = SPK paling awal s/d akhir paling lambat
  dari semua paket.
- **Excel Laporan Pengawasan langsung di folder output** yang diset (tanpa subfolder "LAPORAN MINGGUAN DAN
  BULANAN" / subfolder per paket). Tombol buka Excel tetap menemukan file di letak lama.

### Perombakan UI/UX ke Qt (PySide6) bergaya iOS & pembersihan direktori
- **Migrasi UI ke Qt (`PySide6-Essentials`)**: menggantikan Tkinter/CustomTkinter dengan Qt6 asli agar animasi gulir, sudut membulat, kontrol segmen, grafik kurva S (`QPainter`), dan perpindahan tema Terang/Gelap/Sistem berjalan mulus tanpa flicker.
- **Struktur folder lebih rapi (`scripts/gui/`)**: komponen tampilan dan dialog dipisahkan secara modular ke `scripts/gui/tema.py`, `scripts/gui/komponen.py`, `scripts/gui/dialog_proyek.py`, dan `scripts/gui/dialog_fisik.py`, sementara seluruh link skrip CLI, `Buka GUI.bat`, `jalankan.bat`, dan `build_exe.py` tetap utuh.
- **Pembersihan kode mati**: menghapus fungsi dan dialog lama yang sudah tidak terpakai (`JendelaInput`, `JendelaCetak`, `paket_di`, dan handler tab fisik lama).
- **Laporan Pengawasan tidak lagi berbelit (dari 3 tab menjadi 2 segmen)**:
  - **Buat Laporan**: menyatukan daftar **Sumber Laporan Fisik** (mode segmen *Satu Paket / Gabungan*, tombol langsung **Atur Foto…** & **Ilustrasi…**, klik 2× baris untuk atur foto), **6 kartu Buat Laporan**, **Pengaturan Output** (*Segmented Control* format dokumen & folder simpan), dan **AI Lokal** dalam kartu lipat berindikator status langsung.
  - **Data & Pengaturan Proyek**: kontrak pengawasan 2 kolom ringkas, baris logo/kop/TTD dengan pratinjau, 4 slot ilustrasi paket sejajar 1 baris, catatan pengawas, serta daftar kontraktor fisik otomatis dalam kartu lipat.
- **Bar Aktivitas / Log Proses yang dapat dilipat**: tampil ringkas 1 baris saat idle agar area kerja lega, dan terbuka otomatis saat proses berjalan atau terjadi error.
- **Penyelarasan dialog & Estimasi RAB**: seluruh 10 tab Estimasi RAB (termasuk edit sel tabel langsung, kurva S QPainter, editor analisa, dan harga daerah) serta seluruh dialog diperbarui ke Qt bergaya iOS.

### Format berantai RAB → MC-0 → TS: baris hide tetap tersembunyi
- **Baris yang di-hide di RAB masukan sekarang ikut, tetap tersembunyi** di RAB, MC-0, TS, Mingguan, Realisasi
  Pelaksanaan, Bulanan dan CCO (sebelumnya dibuang). Itemnya tetap dihitung (jumlah & bobot); hasil Scan menampilkan
  "N baris di-hide ikut (tetap tersembunyi di MC-0)". Baris kosong yang di-hide tetap tidak jadi baris pemisah.
  RAB addendum (CCO) dibaca dengan cara yang sama supaya item tersembunyi tidak dianggap dihapus.
- **MC-0 kolom K–W** (MC.O, tambah / kurang, bobot U & V) ikut format volume / harga / jumlah RAB, jadi volume &
  bobot di TS, Mingguan dan turunannya ikut tebal / miring / garis bawah.
- **CCO** ikut format baris MC-0, **Bulanan** ikut format baris Mingguan (tebal / miring / garis, rata, sembunyi).
- Uji LibreOffice: RAB contoh (tebal, miring, garis bawah, baris kosong di dalam grup, 2 item hidden) → MC-0, TS,
  Mingguan, Real Pel, Bulanan, CCO: susunan baris, status hidden & format sama di semua sheet; total bobot 100.

### Estimasi RAB: ganti kode analisa berlaku di semua proyek
- Kode analisa yang diganti di editor analisa kini ikut diperbarui di **semua proyek estimasi tersimpan** yang
  memakainya (sebelumnya hanya proyek yang sedang dibuka). Muncul info daftar proyek lain yang ikut diperbarui.
- Komponen analisa lain yang merujuk analisa tersebut (`→kode`) juga ikut diganti, jadi rincian tidak putus.

### Estimasi RAB: harga per daerah & harga khusus proyek
- Tab Database → Harga: pilihan **Daftar harga** — *Harga dasar (semua proyek)*, *Daerah: …*, atau *Khusus proyek
  ini*. Kolom HARGA DASAR, HARGA (daftar terpilih) dan **BERLAKU** (harga yang dipakai proyek yang dibuka); baris
  yang harganya ditimpa ditandai biru. Filter baru "Beda dari harga dasar".
- **+ Daerah baru…** (kosong atau salinan daerah lain), **Ganti nama…** (proyek pemakai ikut diperbarui),
  **Hapus daerah** (proyek pemakai kembali ke harga dasar), **Kosongkan isian…**.
- Isian harga daerah / proyek hanya untuk komponen yang berbeda; sel dikosongkan = kembali ke harga dasar.
  Urutan berlaku: **khusus proyek > daerah > harga dasar**.
- Tab Setting → **Daerah harga** per proyek. Dashboard menampilkan daftar harga yang dipakai; catatan di sheet
  DASHBOARD Excel ikut menyebutnya.
- **Impor harga (ke daftar terpilih)…** bisa mengisi daftar harga daerah dari workbook tabel HARGA.
- Editor analisa: harga komponen yang tampil = harga berlaku proyek; ubahan disimpan ke daftar harga terpilih.
- Daftar harga daerah tetap ada saat database diimpor ulang; duplikat proyek ikut membawa harga khusus proyek.
- Perbaikan: isian harga "1.500" / "300.000" kini dibaca sebagai ribuan (sebelumnya terbaca 1,5 / 300).

### Estimasi RAB: semua bisa diedit (pekerjaan yang tidak ada di analisa)
- **+ Item ls**: pekerjaan lump sum (mis. mobilisasi) — satuan ls, volume 1, harga diisi langsung. Item berharga
  manual tanpa satuan otomatis bersatuan *ls*; kolom SATUAN di RAB kini bisa diubah.
- **Analisa baru…** (panel kanan tab RAB / tab Database → Daftar analisa): susun analisa sendiri — kode, nama
  pekerjaan, satuan, divisi, kelompok, komponen dari daftar harga atau komponen baru, koefisien, dan harga komponen;
  harga satuan langsung terlihat. Analisa yang dibuat dari baris RAB terpilih langsung dipakai di baris itu.
- **Edit… / Duplikat & ubah…** untuk analisa yang sudah ada (ganti kode ikut memperbarui baris RAB proyek yang
  dibuka); **Hapus** analisa.
- Tab Database → **Harga upah / bahan / alat**: kategori, nama, satuan dan harga bisa diubah langsung;
  **+ Komponen baru…**; hapus komponen yang tidak dipakai.
- Analisa & komponen buatan / ubahan sendiri ditandai dan **tetap ada saat database diimpor ulang**; saat impor
  ulang bisa juga mempertahankan harga yang sudah diisi.

### Menu baru: Estimasi RAB
- Menu **Estimasi RAB** di sidebar (dan kartu di Dashboard): RAB berbasis database AHSP yang dihitung langsung di
  aplikasi, tanpa rumus Excel.
- Tab: **Dashboard** (nilai RAB, PPN, komposisi upah/bahan/alat, ringkasan RAP, kebutuhan, jadwal, realisasi,
  pemeriksaan otomatis) · **Setting** (identitas, PPN, Overhead & Profit, pembulatan, parameter RAP & jadwal,
  6 pihak pengesahan, logo kop) · **RAB** (judul kelompok & item, kode AHSP, volume, harga manual; cari analisa
  dengan 2 kata kunci, lihat rincian komponen, pakai ke baris / jadikan item baru) · **Rekap** · **RAP** (upah,
  bahan, alat, lain/subkon × faktor pelaksanaan, overhead, risiko, laba, margin, status AMAN/WASPADA/RUGI,
  rekonsiliasi sumber laba) · **Kebutuhan** (rencana belanja bahan/upah/alat, dicocokkan dengan biaya langsung) ·
  **Analisa** (rincian analisa yang dipakai) · **Jadwal** (otomatis atau MULAI/DURASI sendiri, kurva S) ·
  **Progres** (realisasi kumulatif per periode, deviasi, nilai prestasi, kurva rencana vs realisasi) ·
  **Database** (impor / ganti database AHSP, impor harga saja, ubah harga, ekspor, template kosong).
- **Database AHSP** diisi sekali lewat menu Database (impor workbook Excel berisi tabel HARGA, ANALISA, DETAIL) dan
  dipakai semua proyek; bisa diganti kapan saja. Aplikasi tidak membawa isi database apa pun.
- **Proyek estimasi**: proyek baru (bisa menyalin setting), buka, ganti nama, duplikat, hapus, dan impor isian dari
  workbook estimasi Excel yang sudah ada. Data proyek disimpan di AppData (`data\estimasi\proyek\`); hasil
  Excel/PDF di folder pilihan pengguna. Logo hanya dirujuk path-nya.
- **Ekspor** Excel (DASHBOARD, RAB + terbilang, REKAP, ANALISA, RAP, KEBUTUHAN, JADWAL + kurva S, PROGRES + kurva S;
  kop, pengesahan, siap cetak A4) dan PDF (Excel di Windows / LibreOffice).
- Hitungan diuji sama persis dengan workbook acuan: total RAB, PPN, komposisi, RAP, laba & margin, kebutuhan,
  kurva rencana, realisasi & nilai prestasi. Komponen analisa yang merujuk analisa lain (kode `→…`) kini ikut
  dihitung dari rincian analisa yang dirujuk.

### Laporan Pengawasan: Proyek (lanjutkan tiap minggu)
- Bar **Proyek** di atas tab Laporan Pengawasan: *+ Proyek baru…*, *Buka proyek…* (daftar proyek dengan jumlah
  file, laporan terakhir & tanggal diubah; ganti nama / hapus), *Ganti nama…*. Buka proyek = semua isian kembali
  seperti terakhir, tinggal lanjut minggu berikutnya.
- Yang disimpan di AppData (`%APPDATA%\laporan-pengawasan\data\proyek\<proyek>\`) hanya **data**: isian
  kontrak, catatan/kendala, lokasi file laporan fisik, lokasi logo/tanda tangan, ilustrasi, peta & foto per minggu,
  pilihan format/folder hasil, dan laporan terakhir yang dibuat.
- Logo, tanda tangan, ilustrasi, peta & foto **tidak pernah disalin atau dibuat ulang**: dipakai langsung dari
  tempat asalnya. Melepas foto/gambar hanya menghapus rujukannya, file aslinya tidak disentuh.
- File laporan fisik dan hasil Excel/Word/PPT/PDF tetap di folder pilihan pengguna.
- Ilustrasi (denah / tampak / potongan) & peta lokasi dipilih **per paket** di tab *2. Data kontrak & logo*
  (klik kolom Denah/Tampak/Potongan/Peta di tab 1 langsung menuju ke sana).
- Pemakai versi lama: isian yang ada otomatis menjadi proyek pertama; foto di folder `FOTO - <nama file>` tetap
  terbaca.

### Perbaikan: "Document not saved" saat membuat PDF Laporan Pengawasan
- Excel/Word gagal menulis ke folder hasil di Google Drive / jaringan (folder `~pdf_sementara` yang baru dibuat
  masih dikunci sinkronisasi). Kini PDF per sheet, file Excel & Word dikerjakan di folder TEMP lokal lalu disalin
  ke folder hasil oleh Python; ekspor PDF yang gagal diulang sekali dengan nama sederhana, dan bila tetap gagal
  muncul pesan yang jelas (tutup file yang masih terbuka / pilih folder lokal).

### Laporan Pengawasan: pilihan format & folder hasil
- Kartu Pilihan: Hasil = Excel/Word | Excel/Word + PDF | PDF saja (menggantikan centang "tanpa PDF"). PDF saja:
  Excel/Word tetap dibuat sebagai bahan PDF lalu dihapus (`buat_laporan.py --hanya-pdf`).
- "Simpan di" + tombol Pilih…: folder hasil laporan (juga PPT di subfolder PRESENTASI); kosong = folder
  LAPORAN PENGAWASAN di sebelah file laporan fisik. Pilihan diingat.
- Jendela Foto: tombol Isi sekaligus / Hapus semua / Buka folder dihapus (cukup per slot).

### Laporan Pengawasan: sheet sesuai periode, foto per slot
- Laporan Mingguan / Bulanan (Excel): file hanya berisi sheet periode yang dipilih (mis. M (3) & M (4)) ditambah
  Database & TS; sheet M / B lain dihapus sebelum disimpan (sheet M & B hanya merujuk Database & TS).
- Jendela Foto: 4 slot placeholder dengan susunan sama seperti laporan (1 kiri atas, 2 kanan atas, 3 kiri bawah,
  4 kanan bawah); tiap slot dipilih / diganti / dihapus satu per satu (file foto_<slot>), "Isi sekaligus" tetap
  ada. Daftar minggu menampilkan slot terisi (mis. 2/4).
- Di laporan, foto dipasang sesuai nomor slotnya: slot kosong dibiarkan kosong, foto lain tidak bergeser.

### TS digeser manual -> Mingguan, Bulanan, Realisasi ikut
- Draf "dalam minggu ini" di Laporan Mingguan (isian "draf dari rencana kurva S", di file yang sama dengan TS) kini
  RUMUS: volume x bobot minggu itu di TS / bobot item. Bobot rencana yang digeser manual di sheet TS langsung
  menggeser draf Mingguan, lalu Bulanan (rekap dari Mingguan) dan Realisasi Pelaksanaan. Rencana kumulatif
  Mingguan/Bulanan dan rencana per item Real Pel memang sudah rumus ke TS. Mingguan Add (addendum) tetap nilai.
  Diuji: item dipindah minggu 2 -> 3 di TS; TS per minggu & kumulatif, Mingguan (RENCANA & draf), Real Pel ikut.

### Time Schedule: kurva S baku (naik lalu turun simetris)
- Rencana PER MINGGU kini berpola 1, 2, 3, ..., puncak, ..., 3, 2, 1 (mis. 6 minggu: 8,3 / 16,7 / 25 / 25 / 16,7 /
  8,3 %), sehingga kumulatifnya berbentuk S. Item diurutkan menurut jadwal (tahap, baris RAB) lalu dideret di
  kurva itu: item kecil tetap utuh 1 minggu; item besar (> separuh sasaran minggunya / >= 12 %) dibagi ke minggu
  yang dilaluinya; tahap perhalusan menggeser item ke minggu tetangga (maks. 2 minggu) bila membuat pola lebih
  mulus. Uji 12 proyek (6-18 minggu): semuanya naik-lalu-turun, selisih rata-rata 0,08 % per minggu dari pola
  ideal; tanpa minggu kosong. Menggantikan pembentukan kurva dari rata-rata realisasi.
- Waktu susun tetap instan (+/- 0,02 dtk untuk 136 item / 18 minggu).

### Laporan Pengawasan: nama file seragam <jenis> <nama folder>
- Excel `Laporan Pengawasan <folder>.xlsx`; PDF `Laporan Pengawasan <folder>.pdf` (lengkap), `Laporan Akhir
  <folder>.pdf`, `Pengawasan Mingguan I-III <folder>.pdf` / `Pengawasan Bulanan II <folder>.pdf`; Word `Cover`,
  `Laporan Akhir`, `Pembatas <label>`, `Belakang` + ` <folder>.docx`; PPT `Presentasi Mingguan V <folder>.pptx`.
- Nama folder = folder proyek (subfolder bawaan LAPORAN PENGAWASAN / PRESENTASI / LAPORAN FISIK dilewati); satu
  fungsi `nama_hasil()` dipakai bersama Laporan Fisik, Laporan Pengawasan & PPT.

### Nama file hasil: <jenis> <nama folder>
- File hasil Laporan Fisik kini bernama `<jenis> <nama folder hasil>.xlsx`, mis. `MC0 SDN 2 Sangkan Gunung.xlsx`,
  `TS ...`, `Re-Schedule ...`, `Laporan Fisik ...`, `CCO I ...`, `Mingguan ...`, `Mingguan Add ...`, `Bulanan ...`,
  `MC100 ...`, `Real Pel ...`; dari dashboard: `Harian minggu V ...`, `Mingguan ...`, `Bulanan ...`, `TS ...`, PDF
  `Laporan Fisik ...`. Subfolder hasil bawaan (mis. "LAPORAN FISIK") memakai nama folder proyek di atasnya.

### Time Schedule belajar dari TS buatan pengawas
- Bank pola bawaan kini memuat `ts_aturan`: cara menyusun TS yang dipelajari dari TS buatan pengawas (4 contoh;
  hanya parameter umum): K3/persiapan cukup minggu 1, item 1 minggu dan 2 minggu bila bobot >= 12 % (diskalakan
  untuk proyek lebih panjang), jeda antarbangunan & pembagian jendela tahap disetel otomatis, item kecil tetap utuh
  di satu minggu (tidak terbelah oleh pembentukan kurva).
- RAB per JENIS PEKERJAAN (grup Beton, Kusen, Atap, Plafon, Cat, Listrik) dikenali otomatis dan dijadwalkan sebagai
  satu rangkaian tahap (dulu tiap grup dianggap bangunan terpisah sehingga cat/kusen jatuh di minggu awal).
- Tahap yang sering salah kenal: "Batu Kosong" = pondasi; "Ring-ring / Tatab / Grantangan" = rangka atap.
- Uji adil (belajar dari 3 TS, uji di TS ke-4): bobot di minggu yang sama dengan TS pengawas 41 % -> 45 %; akurasi
  kurva terhadap realisasi 27 proyek tetap jauh lebih baik dari aturan lama (8,9 % vs 11,9 %).
- `pola_jadwal.py - --ts FILE...` mempelajari ulang dari contoh TS baru (sheet TS + MC-0).
- Perbaikan format: sel minggu TS yang formatnya tercecer di template (mis. minggu ke-4 baris sub-item tanpa 0,000 /
  garis bawah) kini disamakan dengan minggu 1.

### Bobot MC-0: total tepat 100,000
- Kolom bobot MC-0 (V, dipakai TS / Mingguan / Bulanan) dibulatkan 3 desimal lalu selisih total dikoreksi: bila
  jumlah pembulatan kurang/lebih (mis. 99,999 / 100,001), item yang selisih pembulatannya paling dekat 0,0005
  mendapat +/-0,001 (metode sisa terbesar). Berupa RUMUS Excel (kolom bantu AA/AB di luar tabel), jadi tetap benar
  bila volume MC-0 diubah. Total di baris REAL COST = ROUND(SUM,3) = 100,000.
- Jadwal dari RAB tanpa kolom bobot memakai aturan yang sama (dulu seluruh sisa ke item terbesar).

### Buat Laporan Lengkap: tombol selalu terlihat
- Tab 3 (Laporan & generate / Bagian & generate): tombol "Buat Laporan Lengkap" / "Generate" dipasang tetap di
  bawah, isian di atasnya bisa digulir; tinggi jendela menyesuaikan layar (laptop 768 px tidak terpotong).

### Laporan Pengawasan: hasil Excel cukup .xlsx
- Laporan Mingguan/Bulanan/Lengkap Excel kini hanya menghasilkan `.xlsx` (tanpa makro). Template diisi di salinan
  kerja di folder sementara lalu disimpan sebagai .xlsx; salinan `.xlsm` tidak lagi tertinggal di folder hasil, dan
  `.xlsm` sisa versi lama di folder hasil dihapus otomatis.

### Privasi: template & bank pola tanpa data kontrak
- Template Word/Excel bawaan dibersihkan dari data kontrak nyata: nama paket, dinas/OPD, kontraktor, konsultan,
  nama personil, nomor/nilai/tanggal SPK, lokasi, kop & logo instansi/perusahaan (diganti gambar kosong), nama
  pembuat dokumen, komentar bertanda nama, path folder pengguna, 5.668 nama range rusak. Teks yang diganti script
  kini berupa penanda `[[PEKERJAAN]]`, `[[KONSULTAN]]`, `[[NO SPK]]`, dst.
- Perbaikan yang ikut terbawa: footer Laporan Akhir dulu selalu menampilkan nama konsultan template (pencarian
  peka huruf besar) -> kini nama konsultan dari data; logo konsultan di bawah Cover/Pembatas kini memakai logo
  perusahaan yang diatur di app (dulu selalu logo bawaan template).
- Logo bawaan (`src/logo_opd.png`, `src/logo_perusahaan.png`) tidak lagi ikut di exe: atur logo sendiri di tab
  Data kontrak & logo.
- Kota tanda tangan tidak lagi bawaan; isian baru **Kota** di form data kontrak (kosong = kabupaten/kota dari
  lokasi kontrak).
- `scripts/cek_privasi.py` dijalankan setiap build exe: build gagal bila file bawaan berisi pola data kontrak/
  identitas (nama CV/PT, NIP, wilayah/instansi bernama, nomor SPK, nilai rupiah, path pengguna, pembuat dokumen).

### Time Schedule & Laporan Harian belajar dari pengalaman (bank pola)
- Bawaan aplikasi baru: `template/bank_pola_jadwal.json`, pola jadwal hasil belajar dari 42 laporan fisik yang
  sudah selesai (sekolah, pasar, gedung, dll). Isinya hanya statistik gabungan anonim (tanpa nama paket,
  kontraktor, tanggal, nilai; pola dari < 3 proyek tidak disertakan). Semua pengguna mendapat bank yang sama
  lewat update aplikasi.
- Time Schedule (MC-0 -> TS, dan tombol Susun di editor jadwal): urutan item tetap dari aturan tahap, tetapi
  sebaran bobot per minggu dibentuk mengikuti kurva S REALISASI rata-rata proyek nyata. Diuji adil (proyek yang
  diuji tidak ikut dipelajari, 27 proyek): selisih kurva rencana terhadap realisasi rata-rata 8,1 % (aturan lama
  11,9 %, TS buatan kontraktor 12,0 %). Serpihan < 15 % bobot item digabung ke minggu sebelahnya supaya TS rapi.
  Item yang diubah manual (mulai/durasi) kembali dibagi rata. Editor jadwal menampilkan "kurva S dari pengalaman
  N proyek".
- Laporan Harian: dalam satu minggu, pekerjaan yang di lapangan biasanya lebih dulu (galian, beton) dijadwalkan
  di awal minggu, kusen/plafon/cat belakangan; di dalam satu elemen beton tetap besi -> bekisting -> cor.
- `pola_jadwal.py FOLDER` membangun ulang bank dari folder laporan fisik (pembaca toleran untuk format lama:
  tanpa sheet Database, sheet Ming/M (1)/lap Minggu 1/WEEK, satu sheet per minggu, file .xls).

### Laporan Pengawasan: TS dipotong sesuai jumlah minggu, foto di dialog Mingguan/Bulanan
- Sheet TS (dan TS Add): kolom minggu setelah minggu terakhir proyek disembunyikan (template 14 minggu),
  grafik dipersempit mengikuti tabel, garis rencana & realisasi hanya sampai minggu terakhir; legenda
  "Garis Realisasi" digeser ke kolom yang tampak.
- Foto dokumentasi dipilih saat Buat Laporan Mingguan / Bulanan (juga PPT): tiap baris minggu/bulan punya
  jumlah foto + tombol "Foto…" (bulan: membuka minggu pertama bulan itu; banyak file: pilih file dulu).
  Tombol "Foto per minggu…" di tab Sumber dihapus.

### Folder hasil yang tidak bisa ditulisi
- Laporan Lengkap / MC-0 / Perbarui File Lama mengecek folder hasil di awal. Folder yang tidak bisa ditulisi
  (mis. Google Drive *Other computers* = cadangan komputer lain, hanya-baca dari PC ini) langsung diberi pesan
  jelas + saran memilih folder lain, bukan galat "No such file or directory" di tengah proses.
- Laporan CEK RAB yang gagal disimpan tidak lagi menghentikan pembuatan MC-0.
- Pesan "langkah sebelumnya sudah tersimpan" tidak muncul lagi bila yang gagal langkah pertama.

### Template laporan mingguan / bulanan: header tanpa warna
- Header kop (logo konsultan, judul laporan, kop dinas — baris 3–10 sheet M (1), juga dipakai laporan bulanan)
  kini **tanpa isian warna (no fill)**, sehingga gambar kop tidak tampak beda warna dengan latarnya. Judul bagian
  (Informasi Umum, Illustrasi Bangunan, Progres Report) tetap berwarna; garis, gambar & macro template tidak berubah.

### Laporan Pengawasan: periode dipilih saat membuat laporan
- Kartu *Folder hasil* & *Periode* dihapus dari tab Sumber; hasil selalu di folder 'LAPORAN PENGAWASAN' di sebelah
  file laporan fisik (tombol *Buka folder hasil* di tab Buat laporan).
- Klik **Laporan Mingguan / PPT Mingguan** → jendela daftar minggu yang sudah ada realisasinya (periode tanggal &
  realisasi %) untuk dicentang (Semua / Kosongkan / Terakhir saja); **Bulanan / PPT Bulanan** sama dengan daftar
  bulan. Pilihan terakhir diingat.

### Laporan Pengawasan: arahan deviasi minus di Excel, foto per minggu
- Laporan **Mingguan & Bulanan (Excel)**: bila deviasi minggu / bulan itu negatif, catatan pengawas ditambah
  arahan: penyedia jasa diinstruksikan menambah tenaga kerja (tukang & pekerja) dan mengatur ulang waktu kerja
  (penjadwalan ulang, lembur / shift); deviasi < -5 % + rencana percepatan.
- Tombol **Foto per minggu…** (tab Sumber): pilih file → daftar minggu (periode & jumlah foto) → pilih foto
  (maks. 4, dengan pratinjau) / hapus. Foto disalin ke folder 'FOTO - <nama file>\\dokumentasi\\minggu_N' milik
  file itu (tidak tercampur antar lokasi) dan dipakai laporan mingguan, bulanan & PPT.

### Laporan Pengawasan: data pengawasan vs kontraktor, mode banyak lokasi, arahan deviasi minus
- File laporan fisik dikenali cukup dari adanya sheet **Laporan Mingguan** (tanpa pilihan sheet).
- Tab *Data kontrak*: form hanya **data pengawasan** (Pemberi Tugas, Pekerjaan, Lokasi, Tahun, Konsultan, No. /
  Tanggal SPK, Nilai Kontrak). **Data kontraktor** (penyedia, No. / Tanggal SPK, nilai, waktu) tampil otomatis dari
  laporan fisik terpilih (tidak diketik → tidak tumpang tindih). **Impor data kontrak (Word / Excel / txt)** hanya
  mengisi data pengawasan (No. / Tanggal / Nilai sesudah 'Kontraktor Penyedia' diabaikan).
- Tab *Sumber*: mode **Satu paket (1 lokasi / 1 kontraktor)** atau **Banyak lokasi / kontraktor** (laporan
  gabungan, pembatas per lokasi); mode satu hanya boleh 1 file tercentang.
- PPT: bila deviasi minggu / bulan itu negatif, narasi (AI maupun kalimat baku), catatan pengawas & tindak lanjut
  menginstruksikan **penambahan tenaga kerja (tukang & pekerja) dan pengaturan waktu kerja (penjadwalan ulang,
  lembur / shift)**.

### Laporan Pengawasan: desain ulang, sumber = file laporan fisik
- Perbaikan: paket memakai file .xlsx pertama di folder (mis. DATA KONTRAK.xlsx) → galat 'Sheet jadwal (TS / SC /
  SC add) tidak ditemukan'. File laporan fisik kini dikenali dari isinya (sheet Database + TS/SC + Mingguan).
- Halaman disusun ulang seperti Laporan Fisik: **1. Sumber laporan fisik** (tambah file laporan fisik .xlsx
  langsung — hasil menu Laporan Fisik; tiap file = 1 paket, nama paket = lokasi di Database; kolom realisasi,
  gambar & foto; folder hasil; periode) · **2. Data kontrak & logo** · **3. Buat laporan** (kartu Mingguan,
  Bulanan, Akhir, PPT Mingguan, PPT Bulanan, Laporan Lengkap; pilihan tanpa PDF; AI lokal untuk PPT). Tombol tidak
  lagi tertutup panel Proses. Pilihan folder lama otomatis dipindah ke daftar file.
- `buat_laporan.py` / `buat_ppt.py`: opsi `--file` (boleh diulang) sebagai pengganti folder proyek.

### Laporan Harian: Breakdown Analisa dari Laporan Mingguan, bahan dengan stok
- Sheet Analisa di Buat MC-0 **tidak dibuat lagi**. Sebagai gantinya Generate Harian (juga Laporan Lengkap) membuat
  sheet **Breakdown Analisa**: tiap item Laporan Mingguan dicocokkan per baris ke **RAB perencanaan** (file analisa;
  urutan + uraian, satuan harus sama), rujukan harga satuan perencanaan diikuti ke sheet analisanya, lalu
  **volume minggu × koefisien** (rumus, koefisien bisa dikoreksi) → kebutuhan bahan & upah per minggu, rekap bahan
  (butuh / drop / stok) dan rekap upah (OH). Item yang tidak terpasang: AHSP bawaan (ditandai *tebakan*, kuning).
- **Drop bahan dengan stok:** bahan didrop hanya bila stok tidak cukup untuk kebutuhan minggu itu, H-1 sebelum
  hari pertama dipakai (bukan hari Minggu / libur); **pasir, split/kerikil/koral, batu: per truk 8 m3**, tetapi
  bila sisa kebutuhan sampai akhir proyek < 8 m3 cukup sekali drop sejumlah sisa itu dibulatkan naik ke m3 utuh
  berikutnya (0,33 → 1 m3; 3 → 4 m3; 7,2 → 8 m3); semen &
  bahan lain dibulatkan ke atas ke satuan beli (sak, batang, kg, …); sisa jadi stok minggu berikutnya. Laporan
  harian menulis jumlah drop itu di kolom material pada tanggal drop.
- **Satuan beli bahan** (ukuran standar pasar Indonesia, dicari dari katalog / toko): baja ringan (kanal C, reng)
  & besi hollow per batang 6 m; kalsiplank / lisplank per lembar 3 m (lebar 20 cm); pipa PVC per batang 4 m;
  besi beton per batang 12 m (berat = 0,006165 × d² kg/m, SNI 2052; diameter tak pasti mis. '< 12 mm' tetap kg);
  gypsum per lembar 1,2 × 2,4 m; multiplek / plywood per lembar 1,22 × 2,44 m; kabel per roll 50 m; cat per
  galon 5 kg; keramik per dus (40×40 isi 6, 60×60 isi 4, 30×30 isi 11 perkiraan); bata ringan 60×20 cm per m3
  (tebal 10 cm = 83 buah). Bahan sama dengan penulisan beda (huruf besar/kecil) digabung.
- Dialog Generate Harian: isian **RAB perencanaan / file analisa** (otomatis terisi dari file analisa Buat MC-0);
  Laporan Lengkap memakai file analisa dari form-nya.
- Scan RAB (Buat MC-0): file analisa = RAB perencanaan → item RAB penawaran (harga ketikan) dipasangkan ke item
  perencanaan yang sama lalu ke analisanya (kolom Analisa 'ada', keterangan 'RAB perencanaan baris …').

### Laporan Mingguan: item bernomor 'A.1' dkk & centang Mingguan Add
- Perbaikan: baris pekerjaan yang nomornya berpola kepala sub-pekerjaan (mis. 'A.1', 'D.II.B.1') tapi punya volume
  / bobot dulu terbaca sebagai judul, sehingga volume & bobotnya tidak masuk Mingguan (dan item di bawahnya bisa
  hilang). Sekarang baris bervolume / berbobot selalu dibaca sebagai pekerjaan (TS & Mingguan). Uji contoh sekolah:
  87/87 item masuk Mingguan.
- Centang *Mingguan Add* selalu bisa diklik (dulu terkunci bila file belum punya TS Add) dan tidak tercentang
  sendiri; keterangan di bawahnya menunjukkan apakah sheet TS Add (RE - SCHEDULE) sudah ada. Bila dicentang tanpa
  TS Add, muncul pesan untuk membuatnya dulu lewat menu CCO / Addendum.

### Form MC-0: tanpa centang addendum, hasil scan bisa diubah
- Centang *Ada addendum* di tab 1 form Buat MC-0 / Laporan Lengkap dihapus (MC-0 tidak butuh file addendum).
- Tabel hasil **Scan RAB bisa diubah sebelum dipakai ke template**: klik 2x baris → ubah no, uraian, satuan,
  volume, harga satuan. Baris yang diubah ditandai biru; isiannya dipakai saat generate MC-0 / Laporan Lengkap
  (`laporan_lengkap.py --ubah`), file RAB asli tidak diubah.

### Fitur Perbarui Laporan Fisik Lama dihapus
- Kartu *Perbarui Laporan Fisik Lama* (tab Laporan Lengkap), pilihan *Perbarui laporan fisik lama…* di form Buat
  MC-0 / Laporan Lengkap dan `scripts/perbarui_lama.py` dihapus (tidak dipakai).

### Susunan baris berdasar RAB masukan
- Sheet RAB & MC-0 sekarang menyalin **susunan baris RAB masukan persis**: tiap baris kosong di RAB masukan (juga
  di dalam grup) jadi baris kosong di RAB/MC-0, dan tidak ada lagi baris 'Jumlah' per grup tambahan template
  (yang membuat 2 baris kosong di MC-0). REAL COST RAB = jumlah semua item. TS, Mingguan, Real Pel, Bulanan ikut
  (berantai). Uji contoh sekolah: pola baris RAB/MC-0/TS/Mingguan = RAB masukan, REAL COST sama.

### Format baris berantai RAB → MC-0 → TS → Mingguan
- Isian nomor, uraian, volume, satuan, bobot (dan harga/jumlah di RAB & MC-0) mengikuti format baris sumbernya:
  **tebal / miring / garis bawah**, rata & indent (nomor & uraian) dan **sembunyi / tampil**. Tinggi baris
  tidak diubah (tinggi template). RAB & MC-0 mengikuti RAB masukan, TS mengikuti MC-0, Mingguan & Realisasi Pelaksanaan mengikuti TS.
- Uraian grup yang ditulis di kolom lain dari uraian item (mis. grup di C, item di D) tetap terbaca formatnya.
- **Susunan baris seperti rumus '=' baris demi baris:** TS meniru MC-0, Mingguan & Realisasi Pelaksanaan meniru TS,
  Bulanan meniru Mingguan — termasuk setiap baris kosong pemisah (baris kosong yang disembunyikan di sumber tidak
  ikut). Sebelumnya pemisah hanya sebelum kepala grup romawi, sehingga pemisah sebelum sub-pekerjaan hilang.

### Perbaikan scan RAB 'math domain error'
- Scan RAB dengan file analisa yang punya harga analisa nol / negatif / rusak (#VALUE!, NaN) tidak gagal lagi
  dengan 'math domain error'; analisa seperti itu tidak dipakai untuk pembanding harga.

### Tanpa file CEK RAB
- Generate MC-0 / Laporan Lengkap / Perbarui File Lama tidak lagi membuat file '… - CEK RAB.xlsx'. Item tanpa
  analisa tetap ditandai kuning di sheet RAB / MC-0 dan tercantum di log proses.

### Menu CCO / Addendum + Time Schedule RE - SCHEDULE
- Menu **CCO / Addendum** sekarang sekalian membuat **Time Schedule RE - SCHEDULE** (sheet *TS Add*, sampul
  sendiri) — centang di bawah tabel CCO (aktif bawaan), masa pemeliharaan bisa diisi. Di *Laporan Lengkap*, CCO
  selalu diikuti RE - SCHEDULE (tidak harus mencentang Kurva S).
- Kolom RE - SCHEDULE seperti 'SC add': **VOLUME [KONTRAK | ADD. I | sat]** dan **BOBOT [KONTRAK | ADD. I]**.
  KONTRAK = link ke volume / bobot item di TS awal (termasuk item yang dihapus di addendum); item baru '-'.
  Mingguan Add & pembaca TS lain mengenali kolom dari judul tabel (ADD. dipakai), jadi tetap benar.
- Isi RE - SCHEDULE seperti contoh 'SC add': item yang ada di TS awal **tetap di minggu jadwal awalnya** dengan
  bobot CCO; item baru addendum dijadwalkan mulai minggu addendum berlaku.

### Tahap 4: Perbarui laporan fisik lama
- Menu baru **Perbarui Laporan Fisik Lama** (tab *Laporan Lengkap*, juga pilihan di form Buat MC-0;
  `scripts/perbarui_lama.py`): file laporan fisik format lama → **file baru** format template baru (file lama tidak
  diubah). Dibuat: Database (data kontrak + jabatan OPD; *PPK Baru* bila ada), COVER, RAB, MC-0, TS, Mingguan,
  Realisasi Pelaksanaan, Bulanan, Harian (aturan baru), MC-100 — semua saling link.
- TS: sebaran rencana tiap item tiap minggu **persis dari sheet SC/TS lama** (kolom dikenali dari kepala tabel;
  diskalakan ke bobot MC-0 bila bobotnya beda pembulatan). Uji Pasar Rakyat Menanga: kumulatif 14 minggu sama.
- Mingguan: pilihan *dibagi sesuai TS* (draf) atau *kosong* (Harian & MC-100 dibuat belakangan).
- Addendum (CCO, SC add, Mingguan Add) belum ikut — buat lewat menu CCO.

### Real Pel & TS mengikuti contoh pengguna; link tidak putus saat sheet dibuat ulang
- Bar kanan TS & Real Pel kembali **batang hitam skala 0–100 %** seperti contoh (label 100 % di baris item pertama,
  0 % di bawah item terakhir, tinggi batang menyesuaikan jumlah baris). Indikator REN/REAL/DEV dihapus.
- Tanda tangan tetap 4 (kontraktor penyedia = kontraktor pelaksana).
- **Perbaikan penting:** membuat ulang sheet yang dirujuk sheet lain (mis. TS dibuat ulang padahal Mingguan / Real
  Pel / Bulanan me-link ke TS) dulu membuat rumus sheet lain jadi #REF!. Sekarang sheet lama diganti nama dulu,
  rumus sheet lain diarahkan ke sheet baru, lalu sheet lama dihapus; posisi sheet tetap.

### Laporan Harian ikut aturan baru
- Harian yang disimpan ke file laporan itu sendiri (*sama file* / Laporan Lengkap): kop (pekerjaan, lokasi, No/Tgl/
  Nilai SPK, kontraktor, konsultan) & nama penanda tangan (Inspector, Petugas K3, Pelaksana) = **rumus link ke
  Database**; nama & satuan pekerjaan hari ini = **link ke sheet Mingguan** (penomoran RAB ikut). Volume harian
  tetap angka hasil pembagian.
- Tanpa angka 0: tenaga 0 kosong, jumlah tenaga / helm / rompi 0 tampil spasi, 'jumlah yang ditolak' spasi,
  jumlah alat tanpa desimal. Tgl SPK tampil '20 November 2026' (juga di file terpisah).

### Realisasi Pelaksanaan, indikator dinamis, penomoran CCO
- Menu baru **Realisasi Pelaksanaan** (`scripts/realisasi.py`, sheet *Real Pel* template): baris pekerjaan, bobot &
  rencana tiap minggu = link ke TS; REALISASI kumulatif tiap minggu = link ke Laporan Mingguan (minggu tanpa isian
  'dalam minggu ini' kosong), realisasi per minggu & DEVIASI = rumus; grafik kurva S rencana vs realisasi (garis
  realisasi berhenti di minggu terakhir yang ada isian — Excel); sampul sendiri. Ada di tab *Per Laporan* dan
  checklist *Laporan Lengkap*.
- **Indikator persentase dinamis** (TS & Real Pel) menggantikan baji statis: 2 batang berbasis rumus —
  **REN** (rencana kumulatif s/d minggu berjalan, TODAY) & **REAL** (realisasi terakhir; TS mengambil dari Real Pel),
  makin naik makin lebar & pekat per 25 %, angka % sejajar baris rekap + **DEV** (deviasi). Berubah otomatis.
- **CCO**: nomor tidak dibuat ulang — item MC-0 memakai nomor MC-0, item baru memakai nomor RAB addendum.

### Pilih minggu / bulan yang dibuat
- **Laporan Mingguan**: isian *Minggu ke-* (5 · 3-5 · 1,3,5 · terakhir · semua). Disimpan ke file yang sama: hanya
  **blok minggu terpilih** (+ sampulnya) yang dibuat / ditimpa di sheet Mingguan; blok minggu lain & isian
  realisasinya tidak disentuh (rumus "s/d minggu lalu" tetap bersambung). Area cetak = minggu terpilih. Bila
  susunan baris sheet lama berbeda (TS/RAB berubah), proses dibatalkan & file tidak diubah.
- **Laporan Bulanan**: isian *Bulan ke-*; hanya sheet bulan terpilih (+ sampulnya) yang dibuat / diganti.
- **Laporan Harian**: pilihan *Minggu ke-* (sudah ada di dialog Generate).
- Pilihan yang sama ada di **Buat Laporan Lengkap**.

### Penomoran dari RAB & pemisah antar pekerjaan
- **Tidak ada penomoran baru**: nomor dari RAB masukan dipakai apa adanya di RAB, MC-0, TS, Mingguan, Bulanan &
  MC-100 (mis. "A." tetap "A.", "I" tetap "I", "1." tetap "1."). Nomor buatan hanya bila sel nomor di RAB kosong.
- Grup bernomor huruf (A., B.) dikenali sama seperti Romawi (I, II) di semua pembaca sheet.
- TS, Mingguan & Bulanan: **1 baris kosong sebelum tiap kepala pekerjaan** (A., B., ...), seperti RAB/MC-0.

### Form Buat MC-0 / Laporan Lengkap
- Isian **File data kontrak (opsional)** dipindah dari tab 1 ke tab **2. Data kontrak** (di atas isian yang diisinya).

### COVER tanpa halaman kosong
- Sampul ditumpuk rapat **43 baris** (sesuai template, tanpa baris sela ke-44 yang membuat 1 halaman kosong di antara
  sampul). File lama (jarak 44) dikenali per kolom sehingga sampul tambahan tetap sejajar.
- Penanda internal sampul (kolom K) tidak terlihat lagi (dulu teksnya bisa meluber ke halaman sampul di sebelahnya).

### Laporan Lengkap sekali jalan
- Halaman **Laporan Fisik** dibagi 2 tab: **1. Laporan Lengkap** dan **2. Per Laporan** (7 tombol seperti sebelumnya).
- **Buat Laporan Lengkap**: file RAB -> scan -> data kontrak & kop -> **checklist** (MC-0 wajib, Kurva S, Mingguan,
  Bulanan, Harian, CCO / Addendum, MC-100; laporan yang dibutuhkan ikut tercentang otomatis) + pilihan (masa
  pemeliharaan, isi Mingguan draf/kosong, minggu Harian, RAB addendum + tanggal mulai CCO). Semua dibuat berurutan
  ke **satu file** `LAPORAN FISIK - <pekerjaan>.xlsx` (`scripts/laporan_berantai.py`): MC-0 -> Kurva S -> Mingguan
  -> [CCO -> TS Add -> Mingguan Add] -> Bulanan -> Harian -> MC-100. Bila satu langkah gagal, langkah sebelumnya
  tetap tersimpan.

### Laporan Mingguan: tanda tangan konsultan & baris rekap
- Penanda tangan konsultan: **Team Leader** bila ada di Database, selain itu **Inspector** (nama & jabatan ikut
  otomatis bila Database diubah). Laporan Harian tetap Inspector.
- Rekap bawah tiap minggu (file yang sama): RENCANA = link kumulatif Time Schedule, REALISASI = jumlah di atasnya,
  DEVIASI = realisasi - rencana.

### Time Schedule: indikator persentase 0-100 %
- Batang hitam skala di samping kurva S diganti **baji bertingkat per 25 %**: makin ke atas makin lebar & makin
  pekat (biru muda -> navy), label 0 %, 25 %, 50 %, 75 %, 100 % di tiap batas segmen.

### Scan RAB: baris & kolom yang di-hide diabaikan
- Baris yang di-hide (termasuk grup/outline yang dilipat) tidak ikut diimpor; jumlahnya ditampilkan di hasil Scan.
- Kolom yang di-hide tidak dipakai saat mengenali kepala tabel (mis. kelompok harga HPS / negosiasi yang di-hide
  tidak terpilih; uraian di kolom tersembunyi dilewati).

### Bobot dari MC-0
- Bobot TS = **bobot di sheet MC-0** (kolom bobot yang dibulatkan, template: V = ROUND(U,3), atau yang diisi manual
  pengguna) — link bila disimpan ke file yang sama, nilai bila file baru. Mingguan mengacu bobot TS, Bulanan
  mengacu Mingguan (rantai link MC-0 -> TS -> Mingguan -> Bulanan). Peringatan di log bila total bobot MC-0 bukan 100 %.

### Time Schedule: 4 tanda tangan
- TS selalu punya 4 tanda tangan: **PPK, PPTK, konsultan pengawas, kontraktor** — tersebar rata selebar area cetak
  (dulu blok kontraktor ikut terhapus bersama kolom minggu yang tidak terpakai bila proyek < 14 minggu). Nama,
  NIP, jabatan PPK, konsultan & kontraktor link ke Database (jabatan PPK kosong -> "Pejabat Pembuat Komitmen (PPK)").

### Susunan COVER: 1 kolom per jenis laporan
- Sampul jenis baru dibuat **di samping** sampul yang sudah ada (blok kolom A–K berderet ke kanan: MC-0 | TS |
  Mingguan | Bulanan | MC-100 | CCO); Mingguan & Bulanan bertumpuk **ke bawah** di kolomnya. Laporan Harian
  tanpa sampul. Cetak: tiap blok 1 area cetak, 1 sampul per halaman, urut blok kiri ke kanan.
- Excel: **penyebab "Excel tidak menyalin sheet 'TS'"** — lewat otomasi, Copy(After=sheet terakhir) diabaikan
  Excel sehingga sheet tersalin ke workbook baru yang tak terlihat. Semua salinan sheet kini memakai
  Copy(Before=...) (cara yang sudah terbukti di Buat MC-0) lalu sheet terakhir dipindah ke depannya; workbook
  nyasar ditutup tanpa disimpan.
- Excel: salinan sheet dikenali dari daftar sheet sebelum/sesudah (bukan sheet aktif — salah saat Excel
  tersembunyi, penyebab "Excel tidak menyalin sheet 'TS'").

### Perbaikan simpan ke file yang sama (Excel)
- Error saat Buat Kurva S ke file yang sama (sheet COVER tidak tersalin, sheet lain ikut hilang di Excel):
  - sheet COVER **tidak lagi disalin** antar-file: sampul baru dibangun langsung di ujung COVER file tujuan
    (gambar kop dipasang langsung, tidak ada gambar dobel); sampul yang sudah ada dilewati;
  - sheet laporan (TS, Mingguan, ...) disalin satu per satu dan dikenali dari sheet aktif sesudah salin;
  - Excel menolak menyalin sheet yang membawa nama range bentrok (template punya ratusan nama yang juga ada di file
    tujuan): di file sementara, rumus bernama (pekerjaan, nospk, ...) diganti rujukan sel langsung
    (Database!$C$4) dan semua nama range dihapus sebelum sheet disalin;
  - **pengaman**: bila ada sheet lama yang hilang / tidak tersalin, proses dibatalkan dan file TIDAK disimpan;
    daftar sheet sebelum/sesudah ditulis di log.

### Baris pekerjaan link ke sheet sebelumnya (disimpan ke file yang sama)
- **TS** ← MC O: no, uraian, satuan, volume, harga satuan = link; nilai = volume × harga satuan (dihitung di TS),
  bobot = nilai / total, rencana tiap minggu = bobot × porsi minggu itu — ubah volume/harga di RAB, TS ikut.
- **Mingguan** ← TS: no, uraian, volume, satuan, bobot, rencana kumulatif = link.
- **Bulanan** ← Mingguan: no, uraian, volume, satuan, bobot, rencana = link; volume bulan lalu / bulan ini = jumlah
  sel "dalam minggu ini" di Mingguan (Bulanan Add: dari Mingguan & Mingguan Add).
- **MC-100** ← MC O (atau CCO) + Mingguan: kolom kontrak & MC-0 = link, volume MC-100 = link ke s/d minggu terakhir
  di Mingguan; jumlah harga = volume × harga satuan.
- **MC O** ← RAB: tidak ada lagi tampilan 0 — isian kosong / 0 tampil spasi (" ") di semua rumus link & perkalian.
- Personil & pejabat (PPK, PPTK, direktur, pelaksana, inspector, dll.) link ke Database.
- Disimpan sebagai file baru (bukan file yang sama): baris ditulis sebagai nilai, karena sheet sumbernya tidak ada.

### Semua data kontrak link ke Database
- Sheet **Database** memuat semua data kontrak; blok baru **E2:F6**: KOP PEMERINTAH, KOP DINAS 1, KOP DINAS 2,
  KOP ALAMAT, PAGU.
- RAB (kop & pagu), COVER (pekerjaan, no/tanggal SPK, kop teks, kontraktor, konsultan, periode), MC-0, TS (kop,
  tanggal minggu, "SPK TANGGAL", "AKHIR SPK"), Mingguan (kop, tanggal minggu, konsultan), Bulanan (kop, tanggal
  bulan), MC-100 dan CCO berisi **rumus link** ke Database — edit sekali di Database, semua sheet ikut berubah.
  Rujukan ke Database tidak lagi dibekukan jadi nilai.
- Periode minggu/bulan link ke tabel minggu/bulan Database; tabel itu **diperpanjang otomatis** bila proyek lebih
  dari 14 minggu / 4 bulan. Minggu yang tidak ada di tabel (mis. sesudah addendum) tetap ditulis sebagai nilai.
- Laporan yang disimpan ke file yang sama: rujukan diarahkan ke Database file itu; file baru membawa Database sendiri.

### Format Database & COVER baru (dari file MC-0 pengguna)
- **COVER** semua laporan memakai template baru `template/TEMPLATE COVER.xlsx` (kop dinas, judul, pekerjaan,
  no. SPK, tanggal SPK, kop kontraktor, kop pengawas). Mingguan/Bulanan: "MINGGU/BULAN KE - III ( TIGA )",
  "PERIODE :", tanggal awal s/d akhir. Sampul tetap ditumpuk di satu sheet COVER.
- **Tiga kop gambar** (dinas, kontraktor, pengawas) dipilih dari PC di form Buat MC-0 (tab Data kontrak), dipakai
  semua menu. Tanpa gambar: kotak diisi nama kontraktor / konsultan; kop dinas dari isian Kop pemerintah/dinas/alamat.
- **Database**: tabel minggu & bulan berupa rumus — minggu I = tanggal SPK s/d hari Minggu pertama, lalu
  Senin–Minggu, minggu terakhir s/d akhir kontrak; bulan = 4 minggu. Semua menu menghitung minggu dari **tanggal SPK**.
- Data kontrak kosong **tetap kosong**: jabatan OPD (tidak lagi "Kepala Dinas Koperasi…" dari template), NIP
  (tidak lagi "0"), pagu (tidak lagi 100.000.000 contoh) & sisa pagu, tanggal SPMK (tidak lagi disamakan SPK).
- Tanggal yang ditulis lewat Excel tidak lagi bergeser (17/11 tertulis 16/11 16:00 karena zona waktu WITA), termasuk tanggal minggu di Kurva S.
- Excel: error "We can't do that to a merged cell" saat mengosongkan isian cover (sel gabungan) diperbaiki: sel gabungan dikosongkan lewat sel kiri-atasnya (bukan ClearContents), sel yang sudah kosong tidak disentuh.

### Perbaikan Buat MC-0
- Error `No module named 'win32timezone'` saat menulis tanggal ke Excel (exe): modul ikut dibundel & dicek `--cek`.
- Tab *2. Data kontrak* bisa digulir (scroll) — isian bawah (Pagu, Kop alamat, …) tidak terpotong lagi.
- Isian "File jadwal (tahap 2)" diganti **File data kontrak**: pilih Excel (sheet Database laporan fisik, atau
  lembar apa pun berisi label : isi seperti *Nama Pekerjaan*, *Nomor Kontrak*, *Nilai Kontrak*, *PPK*, *NIP*)
  → isian tab 2 terisi otomatis.

### Nama exe: `Civil AI Workspace.exe`
- Build menghasilkan `Civil AI Workspace.exe`; rilis tetap memuat salinan `LaporanPengawasan.exe` (sha256 sama)
  supaya exe lama (build ≤ 28) tetap bisa update.
- Exe bernama lama atau `Civil.AI.Workspace.exe` (nama unduhan) mengganti namanya sendiri saat dibuka, memperbarui shortcut Desktop/Start Menu/taskbar
  yang menunjuk ke nama lama, lalu menyegarkan cache ikon Windows (`ie4uinit.exe -show`) — tidak perlu langkah manual.

### Tampilan baru (CustomTkinter) & exe mandiri teruji
- **UI baru** modern & minimalis: sidebar menu (Dashboard, Laporan Pengawasan, Laporan Fisik), versi & tombol update di sidebar, mode **Terang / Gelap / Sistem** (tersimpan), kartu membulat dengan ikon, alur RAB → MC-0 → Kurva S → Mingguan → Bulanan/Harian/MC-100, panel Proses ringkas, tab bergaya segmen, tabel & dialog senada. Komponen di `scripts/ui.py` (pola ttk) sehingga semua dialog lama ikut bergaya baru tanpa mengubah logikanya.
- **Exe mandiri**: semua template & modul sudah di dalam exe; build kini juga menjalankan **uji mandiri** (`LaporanPengawasan.exe --uji`): buat RAB contoh → scan → baca → jadwal otomatis, buka semua template & AHSP, impor semua modul laporan — build gagal bila ada yang tidak ikut terbundel. Yang tetap dibutuhkan di PC: Microsoft Excel (mengisi template tanpa merusak rumus/grafik).

### CCO / Addendum (dua sumber: MC-0 sebelum addendum, CCO sesudahnya) — format laporan Menanga
- **CCO / Addendum** (`scripts/cco.py`): sheet **CCO** berlayout MC O: MC0 | CCO | pekerjaan tambah | kurang + REAL COST/PPN/TOTAL, bobot dari jumlah CCO. Volume & harga CCO dari **RAB addendum** (pilih sheet & kelompok harga; item dicocokkan ke MC-0 menurut uraian + satuan) dan/atau **isian tabel di app** (ubah volume/harga, tambah/hapus item baru). Item baru disisipkan di grupnya sesuai urutan RAB addendum, volume MC0 "-", kuning. Tanggal berlaku & nomor addendum disimpan di sheet CCO. Sampul "ADDENDUM / CCO". Diuji: hasil sama persis dengan CCO Menanga (MC0 342.034.185, CCO 342.033.265, tambah 29.338.255, kurang 29.339.175).
- **Kurva S dari sheet CCO** = sheet **TS Add** (judul RE - SCHEDULE, jadwal disusun ulang penuh dengan bobot CCO), sampul sendiri.
- **Mingguan Add** (centang di Buat Laporan Mingguan): mulai minggu yang memuat tanggal addendum, item/volume/bobot CCO dari TS Add; "s/d minggu lalu" minggu pertama = s/d minggu sebelumnya di sheet Mingguan (item dicocokkan menurut uraian; item baru dari 0). Sheet Mingguan lama tidak disentuh. Peringatan bila progres sebelum addendum melebihi volume CCO.
- **Bulanan**: bila ada Mingguan Add → bulan sebelum bulan addendum = "Bulanan I.." (item MC-0), bulan addendum dst. = "Bulanan Add II.." (item CCO, minggu sebelum addendum diambil dari Mingguan).
- **MC-100**: bila ada CCO → baris CCO (termasuk item baru), KONTRAK = MC0, kolom tengah = CCO, volume MC-100 = realisasi s/d minggu terakhir Mingguan Add.

### Sampul otomatis, Laporan Mingguan, Bulanan, MC-100
- **Sampul** (`scripts/sampul.py`): satu sheet **COVER**, 1 sampul per halaman, hanya untuk laporan yang dibuat: MC-0 (1), Time Schedule (1), Mingguan (tiap minggu), Bulanan (tiap bulan), MC-100 (1), Addendum. Simpan ke file yang sama → sampul ditambahkan ke COVER yang ada (sampul yang sudah ada dilewati); file baru → COVER berisi sampul laporan itu saja. Periode minggu/bulan ditulis sebagai nilai (dulu #NAME?), logo konsultan di kotak "KONSULTAN PENGAWAS", nama kontraktor bila kop kontraktor belum dipilih.
- **Buat Laporan Mingguan** (`scripts/mingguan.py`): dari sheet TS; 1 blok per minggu (s/d lalu | dalam minggu ini | s/d ini | % | thd bobot), jumlah blok = jumlah minggu TS; "Dalam minggu ini" **draf dari rencana kurva S** atau **kosong**; rencana/realisasi/deviasi; dicetak 1 minggu per halaman.
- **Buat Laporan Bulanan** (`scripts/bulanan.py`): rekap tiap 4 minggu sampai selesai, 1 sheet per bulan (format "ppk lama", 1 PPK), rencana = kumulatif minggu terakhir bulan itu.
- **Buat MC-100** (`scripts/mc100.py`): struktur MC O, kolom KONTRAK & MC.O dari MC-0, volume MC.100 = realisasi s/d minggu terakhir Mingguan (item tanpa harga/bobot = MC-0); daftar item kurang/lebih ditampilkan.
- Laporan yang disimpan sebagai file baru ikut membawa sheet **Database** (data kontrak) supaya laporan berikutnya dari file itu tetap punya kop & tanda tangan.
- Perbaikan: rumus array (`{=...}`) di kop ikut dibekukan; nama lokal `Print_Area` warisan template tidak lagi menimpa area cetak; gambar ikut tersalin saat sampul ditambahkan ke COVER lain (LibreOffice); skala cetak dihitung agar pas halaman.

### Buat Kurva S (`scripts/kurva_s.py`, `scripts/jadwal.py`)
- Tombol **Buat Kurva S** aktif: pilih file berisi MC-0 → Scan → pilih sheet MC-0 (MC O disarankan otomatis) → tgl SPMK & waktu terisi dari sheet Database (bisa diubah) → **jadwal otomatis** → koreksi di tabel app (mulai minggu & durasi, bisa banyak baris sekaligus) dengan pratinjau kurva S → Generate.
- Minggu = minggu kalender **Senin–Minggu** (minggu I dari tgl SPMK s/d hari Minggu pertama, minggu terakhir s/d akhir kontrak), sama dengan laporan mingguan/harian.
- Jadwal otomatis meniru kurva S contoh: tahap kerja dikenali dari nama item (persiapan, bongkar, tanah, pondasi, struktur, dinding, rangka atap, penutup atap, kusen, plafon, plester, lantai, instalasi, cat, akhir); persiapan di minggu 1 (SMKK 2 minggu); tiap bangunan (grup RAB) urut tahap, bangunan berikutnya mulai beberapa minggu kemudian; jendela tiap tahap bersambung tanpa minggu kosong.
- Sheet **TS** dari template: baris mengikuti MC-0, kolom minggu disisip/dihapus sesuai jumlah minggu (rumus rencana/kumulatif, grafik kurva S & batang masa pemeliharaan ikut menyesuaikan), teks SPK / akhir SPK / masa pemeliharaan dari data, kolom NILAI (dulu #REF!) diisi, bobot total tepat 100. Bobot per minggu = angka biasa (bisa diedit di Excel). Kop & tanda tangan dibekukan jadi nilai sehingga TS bisa disimpan sebagai file baru atau ditambahkan ke file MC-0.
- Baca MC-0: judul KONTRAK / MC.O / PERHITUNGAN TAMBAH KURANG / JMLH dikenali; volume & jumlah diambil dari kelompok MC.O (bukan kontrak).
- Perbaikan: baris "II.1 Pekerjaan …" kini sub-grup (dulu terbaca grup karena diawali kata PEKERJAAN); "Tambahkan ke file yang sama" lewat LibreOffice kini membawa pengaturan halaman (kertas, muat 1 halaman); objek template tidak lagi tergandakan saat baris pola disalin; error unduhan di jendela Update kini tampil dengan benar.

### Scan RAB: lampiran BA klarifikasi/negosiasi (beberapa kelompok harga)
- Sheet dengan beberapa kelompok harga berdampingan (mis. **HPS | PENAWARAN TERKOREKSI | HASIL NEGOSIASI**, masing-masing H.Satuan / Total sblm pajak / Pajak / Jml harga) kini terbaca. Nama kelompok diambil dari judul gabungan di atasnya.
- Jendela pilih sheet menampilkan **Kolom harga yang dipakai** + total tiap kelompok (bawaan: paling kanan = hasil akhir). Yang dipakai: harga satuan & jumlah **sebelum pajak**; tarif PPN dibaca dari judul kolom Pajak (0,11 / 11,00).
- Judul kolom tidak baku dikenali: "H,SATUAN", "SATUA/N" (terpotong 2 baris), "NO,", "TOTAL", "sblm pajak", sel judul gabungan. "Penyedia : …" di kop → data kontraktor.
- Tanpa sheet bernama RAB, sheet terlihat pertama yang bertabel dipakai otomatis. CLI: `--kelompok n`.
- Perbaikan: kop RAB hasil tidak lagi menyisakan teks proyek contoh template (contoh) bila data kontrak kosong.

### Buat MC-0: pilih sheet RAB, isi hasil Database + RAB + MC-0
- Alur: pilih file Excel → **Scan** (semua sheet diperiksa) → app **menanyakan sheet mana yang dipakai sebagai RAB** (sheet bertabel volume/satuan/harga diberi ✓, pilihan otomatis ditandai hijau, sheet tersembunyi bisa ditampilkan) → isi RAB ditampilkan (kuning) → Generate.
- File MC-0 kini hanya berisi **Database, RAB, MC-0** (Cover & Backup MC-0 tidak ikut; volume ditulis sebagai angka).
- `laporan_lengkap.py --sheet <nama>`; `baca_rab.daftar_sheet()`; perbaikan deteksi kepala tabel di baris 1–2.

### Pembaruan otomatis (`scripts/pembaru.py`)
- Saat dibuka, app mengecek build terbaru di repo rilis publik `Adiuta/civil-ai-rilis` (kode sumber tetap private). Kalau ada, muncul tombol oranye **Update tersedia** di kanan atas; klik → unduh (progres) → file dicek (ukuran & sha256) → exe diganti dan app dibuka ulang. Data & pengaturan tidak tersentuh.
- Dashboard: label versi/build, tombol **Cek update**, centang "Cek update otomatis saat dibuka".
- Workflow menulis `INFO_BUILD.json` (nomor build, commit) ke dalam exe dan `versi.json` ke rilis; rilis publik diunggah kalau secret `RILIS_TOKEN` sudah diisi.

### Perbaikan — tombol Buat MC-0 tidak menghasilkan apa-apa
- Tombol **Generate** di jendela Buat MC-0 menutup jendela sebelum membaca judulnya, sehingga proses gagal tanpa pesan (di .exe tidak ada konsol). Sudah diperbaiki.
- Error di tombol/jendela kini muncul sebagai pesan dan disimpan ke `error_terakhir.txt`; log tiap proses disimpan ke `log_proses_terakhir.txt` (folder data app).
- Selesai proses di halaman Laporan Fisik: muncul pesan berisi lokasi hasil + pilihan langsung membuka file; kalau gagal, muncul pesan terakhir dari log.
- Panel *Proses* selalu terlihat walau layar laptop pendek; kartu dashboard Laporan Fisik disusun 4 kolom.

**Laporan fisik lengkap — tahap 1** (`scripts/laporan_lengkap.py`, `baca_rab.py`, `kantor.py`,
`template/TEMPLATE LAPORAN FISIK LENGKAP.xlsx`): template = salinan laporan fisik contoh (dibersihkan dari
5.751 nama range rusak & 221 link file luar sehingga terbuka dalam detik; kop kontraktor & data kontrak dikosongkan).
Dialog GUI "Laporan fisik lengkap": file RAB (+ analisa opsional), **Scan RAB** — item yang harganya tidak merujuk
sheet REKAP ANALISA/analisa, rujukannya #REF!, atau jumlah harganya tidak sama dengan volume × harga ditandai
**KUNING** (tabel GUI, laporan "CEK RAB", dan sheet RAB hasil); form data kontrak; pilih bagian. Tahap 1 membuat
Database, COVER (kop OPD, logo, nama kegiatan), RAB (struktur grup/sub-grup/induk/sub-item dari RAB kontraktor),
BACKUP MC-0 (sheet backup volume kontraktor diimpor, volume RAB merujuknya) dan MC-0 — baris disisipkan di template
lewat Excel (Windows) atau LibreOffice sehingga rumus, grafik, gambar tetap utuh. Tahap 2 (TS/jadwal, MC-100, Real
Pel, Mingguan, Bulanan, Harian), 3 (addendum CCO), 4 (perbarui laporan lama) menyusul.

**Fokus saat ini: laporan harian.** Menu Laporan Fisik lain (cek, kurva S, input progres, mingguan/bulanan,
cetak PDF) ditandai "segera hadir" (kodenya tetap ada). Aturan laporan harian (`scripts/aturan_harian.py`):
1. Kop (pekerjaan, lokasi, no/tgl/nilai SPK, kontraktor, konsultan) + nama Inspector & Pelaksana dari sheet
   **Mingguan**; Petugas K3 dari Database. Semua paket memakai `template/TEMPLATE HARIAN.xlsx`.
2. Volume minggu ini dibagi ke hari kerja berurutan (logika lama).
3. Jumlah tenaga = koefisien OH/satuan × volume hari itu (dibulatkan ke atas; mandor & kepala tukang min. 1).
   Koefisien: file AHSP pengguna → koefisien ACUAN bawaan (perkiraan AHSP PUPR, wajib dicek) → minimum
   1 tukang + 1 pekerja. "Buat template" AHSP kini terisi koefisien acuan untuk dikoreksi.
   **Diperbarui:** default koefisien kini dari **AHSP Cipta Karya SE Bina Konstruksi No. 30/2025** (2.263 analisa,
   dibundel sebagai `template/ahsp_ck_2025.json`, parser `scripts/ahsp_ck.py`). Tiap item laporan fisik ditelusuri
   ke analisanya dari nama (kata kunci, satuan, spesifikasi mutu/campuran/ukuran) dan harga satuan sheet RAB
   (harga = HSP analisa → bukti kuat; harga sama dengan item lain → ikut analisanya). Tenaga, bahan (drop H-1) dan
   peralatan analisa dipakai bila satuan cocok. File AHSP pengguna (template aplikasi atau workbook format Cipta
   Karya) menimpa bawaan. Output harian mendapat sheet **noted**: kode & uraian analisa per item, status (Cocok /
   Cocok (harga) / Perlu dicek / Ikut item lain / Tidak ditemukan / Non-fisik), dan keanehan (satuan beda, harga
   RAB beda jauh, harga RAB sama dengan analisa lain, spesifikasi beda, kode/satuan ganjil di workbook AHSP).
   Koefisien ACUAN perkiraan versi sebelumnya dihapus. Tenaga di luar 4 baris tukang template (mis. Tukang
   Pelitur, Tukang Las) menggantikan baris tukang yang hari itu nol.
   **Perbaikan jumlah tenaga:** (a) analisa varian khusus (keramik *artistik*, variasi/border, motif, jack hammer,
   …) tidak dipilih bila item tidak menyebutnya — sebelumnya "Pasang Keramik 40/40" salah tertelusur ke keramik
   artistik (0,35 OH tukang/m²) → 28 m² = 10 tukang; kini 3.9.8.3 (0,077) → 3 tukang. (b) Lama tiap item dalam
   seminggu dibagi sebanding beban kerja (OH tukang+pekerja), bukan bobot biaya, supaya regu per hari rata.
   (Batas regu per hari sempat ditambahkan lalu dihapus atas permintaan: jumlah tenaga murni koefisien x volume.)
   **Output harian:** 1 sheet per minggu ("Harian M VII", "Harian M VIII", …) + sheet noted. Di noted, nama item dan
   kolom "Lihat di laporan" adalah link ke sel item pada hari pertama dikerjakan (+N hari); catatan per hari
   (bahan > 10 jenis, tenaga tidak muat) juga link ke blok hari itu.
   **Belajar dari laporan harian manual (contoh, AI_LAPORAN/LAPORAN FISIK.xlsx):** alat mengikuti nama & jumlah
   di isian itu (Meteran 5 M, Gergaji, Linggis, Palu, Gunting Besi, Tang Kakatua, Cetok, Roskam, Kavi, Bak Cat, Kuas,
   Kuas Roll, Gunting Baja, Molen, Bak Adukan, …); material = total per item dalam periode (AHSP x volume), datang
   sekaligus H-1 sebelum item mulai, ditulis dalam satuan beli (semen → sak 50 kg, pasir/split → m3, air tidak
   dicatat, dibulatkan ke atas); nama pekerjaan tanpa judul kelompok, diberi lokasi bila pekerjaan yang sama ada di
   beberapa lokasi (mis. "... Tempat Ikat Sapi 1"). Item yang sama di dua lokasi kini dijadwalkan terpisah (dulu
   tertimpa). Tenaga tetap AHSP x volume; kop sesuai label; minggu ikut kontrak.
4. Cuaca pagi & siang: Cerah.
5. Alat dari jenis pekerjaan hari itu (penalaran aturan, jumlah mengikuti jumlah tukang/pekerja); opsional
   ditalar AI lokal (`--alat-ai`), hasil AI divalidasi, aturan bawaan sebagai cadangan.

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
  - Generate laporan (`scripts/generate_fisik.py`, `laporan_fisik.py --generate`): laporan **harian**, **mingguan**,
    **bulanan** dan **kurva S** dibuat dari sheet laporan fisik itu sendiri sebagai template (format, sel gabung,
    lebar kolom, tinggi baris, pengaturan cetak). Pilih minggu/bulan (7, 5-7, 1,3,5, terakhir, semua), output
    **digabung** (1 file, 1 sheet per laporan) atau **dipisah** (1 file per jenis), Excel + PDF.
  - Laporan fisik tanpa sheet **Harian** (mis. contoh) memakai template harian bawaan
    `template/TEMPLATE HARIAN.xlsx` (diambil dari format Harian Menanga); kop & tanda tangan diisi dari
    sheet Database paket itu (nama range `pekerjaan`, `lokasi`, `nospk`, … atau labelnya).
    Harian:
    - Hari & tanggal bahasa Indonesia ("Senin", "13 Juli 2026").
    - Pekerjaan dijadwalkan **berurutan** (tidak barengan tiap hari): tiap item mendapat rentang hari kerja sebanding
      porsi bobotnya minggu itu (min. ½ hari, item kecil berbagi hari), urut baris laporan; dalam satu elemen beton
      pembesian → bekisting → cor. Volume harian = volume minggu ini dibagi ke hari item itu dikerjakan. Judul
      kelompok ditulis di atas item.
    - **Semua hari hari kerja (termasuk Minggu)**, kecuali tanggal di form **Tanggal libur** (tanggal + keterangan,
      tersimpan; CLI `--libur "17-08-2026=HUT RI; 25 Desember 2026"`). Halaman libur: "Libur – keterangan".
    - **AHSP** (`scripts/ahsp.py`, file Excel; template dibuat dari daftar item proyek, nanti lewat form): tenaga =
      Σ koefisien OH × volume hari itu (dibulatkan ke atas); bahan = volume item minggu itu × koefisien,
      **didatangkan H-1** sebelum item mulai, bukan hari Minggu / tanggal libur (dimajukan); bila jatuh di luar periode,
      dicatat di peringatan. Tidak ada koefisien bawaan.
    - Tanpa AHSP: kolom bahan dikosongkan; jumlah tukang dari data harian asli dibagi ke jenis tukang yang sesuai
      pekerjaan hari itu.
    - Alat sesuai pekerjaan hari itu (AHSP, atau kata kunci: beton → molen/ember/sekop, besi → gunting baja/gerinda,
      bekisting → gergaji/palu, …); alat lain 0.
    - Rumus di dalam blok harian (JUMLAH tenaga, helm/rompi, nomor) disalin sebagai rumus agar ikut terhitung;
      rumus yang merujuk luar blok diambil nilainya.
- Build exe otomatis saat push dimatikan sementara (workflow hanya manual).
- Sistem versi: file `VERSION`, versi tampil di judul aplikasi, rilis beta terpisah dari versi final.

## v1 — 19 Nov 2026 (commit `11d8535`, tag `laporan-pengawasan-v1`)

- GUI 3 tab: Data kontrak & logo, Laporan fisik (cek kelengkapan + pilih paket), AI & periode.
- Output: Laporan Mingguan, Laporan Bulanan (pilih periode), Laporan Akhir, PPT Mingguan/Bulanan
  (1 file per periode), Laporan Lengkap (1 PDF).
- Narasi PPT oleh AI lokal (Ollama, default `qwen3:4b-instruct`) dengan pemeriksaan angka.
- Exe standalone Windows (PyInstaller, dibangun GitHub Actions).
