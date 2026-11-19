# Civil-AI

Kumpulan skill AI untuk pekerjaan teknik sipil. Skill dipakai saat ada pekerjaannya saja.
Angka dihitung oleh script, AI hanya membantu menulis, dan pengawas tetap yang memeriksa hasilnya.

| Skill | Isi |
|---|---|
| [`skills/laporan-pengawasan`](skills/laporan-pengawasan/SKILL.md) | Laporan konsultan pengawas dari laporan fisik kontraktor: Excel mingguan/bulanan + kurva S, Word (Cover, Laporan Akhir, Break, Belakang), PDF gabungan, dan PowerPoint mingguan/bulanan. Narasi bisa memakai AI lokal (Ollama). |

## Pakai cepat (Windows)

1. Pasang Python, lalu `pip install --user -r skills/laporan-pengawasan/requirements.txt`
   (atau klik `jalankan.bat` dan pilih **7**).
2. Klik dua kali **`skills/laporan-pengawasan/Buka GUI.bat`**.
3. Tab **Data kontrak & logo**: isi data kontrak konsultan, pilih logo perusahaan, kop OPD dan tanda tangan (sekali saja, tersimpan).
   Tab **Laporan fisik**: pilih folder `DATA FISIK` (per paket: Excel laporan fisik, denah/tampak/potongan/peta, foto `dokumentasi\minggu_N`).
   Centang paket yang mau dibuat (boleh beberapa).
   Tab **AI & periode**: pilih model dan periode (`7`, `5-7`, `1,3,5`, `terakhir`, `semua`), lalu klik salah satu:
   **Laporan Mingguan**, **Laporan Bulanan**, **Laporan Akhir**, **PPT Mingguan**, **PPT Bulanan**, **Laporan Lengkap**.
   Hasil masuk ke `LAPORAN PENGAWASAN` di sebelah `DATA FISIK`. Template Word/Excel sudah ada di app.
4. AI lokal untuk narasi: lihat [`PANDUAN-AI-LOKAL.md`](skills/laporan-pengawasan/PANDUAN-AI-LOKAL.md).

Sebagai skill Claude: salin folder `skills/laporan-pengawasan` ke `<proyek>/.claude/skills/`, atau unggah zip-nya di Claude.
