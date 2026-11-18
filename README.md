# Civil-AI

Kumpulan skill AI untuk pekerjaan teknik sipil. Skill dipakai saat ada pekerjaannya saja.
Angka dihitung oleh script, AI hanya membantu menulis, dan pengawas tetap yang memeriksa hasilnya.

| Skill | Isi |
|---|---|
| [`skills/laporan-pengawasan`](skills/laporan-pengawasan/SKILL.md) | Laporan konsultan pengawas dari laporan fisik kontraktor: Excel mingguan/bulanan + kurva S, Word (Cover, Laporan Akhir, Break, Belakang), PDF gabungan, dan PowerPoint mingguan/bulanan. Narasi bisa memakai AI lokal (Ollama). |

## Pakai cepat (Windows)

1. Pasang Python, lalu klik `skills/laporan-pengawasan/jalankan.bat` dan pilih **7** untuk memasang library.
2. Atur `PROYEK=` di `jalankan.bat` ke folder proyek (default `G:\My Drive\LAPORAN PENGAWASAN`).
3. Pilih **1** (laporan lengkap), **2** (PPT mingguan) atau **3** (PPT bulanan).
4. AI lokal untuk narasi: lihat [`PANDUAN-AI-LOKAL.md`](skills/laporan-pengawasan/PANDUAN-AI-LOKAL.md).

Sebagai skill Claude: salin folder `skills/laporan-pengawasan` ke `<proyek>/.claude/skills/`, atau unggah zip-nya di Claude.
