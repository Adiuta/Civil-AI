# Panduan AI Lokal (offline) untuk Laporan Pengawasan

Laptop teruji: Intel i9 gen 11, RAM 20 GB, NVIDIA GeForce RTX 3060 Laptop (VRAM 6 GB), driver 621.24, Windows 11, Ollama 0.40.16.

## Apa yang dikerjakan AI lokal, apa yang tidak

| Bagian | Dikerjakan oleh |
|---|---|
| Baca laporan fisik, hitung rencana/realisasi/deviasi, bobot, kurva S | **Script Python** (pasti, bisa dicek) |
| Isi Excel/Word/PDF, susun slide, pasang foto | **Script Python** |
| Paragraf uraian progres & kesimpulan di PPT | **AI lokal** (opsional) |

Kalau AI lokal mati, lambat, atau menulis angka yang tidak ada di data, script otomatis memakai kalimat baku.
Jadi laporan **tetap jadi tanpa AI**, dan AI tidak bisa mengubah angka.

## 1. Pasang Ollama

1. Perbarui driver NVIDIA ke versi terbaru (RTX 50-series butuh driver baru agar GPU terpakai).
2. Unduh dan pasang Ollama for Windows dari situs resminya (ollama.com). Setelah dipasang, Ollama jalan di latar belakang (ikon di tray).
3. Buka **Command Prompt**, unduh model:

   ```bat
   ollama pull qwen3:4b-instruct
   ```

   Hasil uji di laptop di atas (prompt narasi mingguan yang sama):

   | Model | Jalan di | Waktu 1 paragraf | Catatan |
   |---|---|---|---|
   | **`qwen3:4b-instruct`** (default) | 100% GPU, 3,2 GB | **±1,7 detik** (49 token/detik) | Langsung jawab, tidak menebak penyebab |
   | `qwen3:4b` | 100% GPU | ±44 detik | Tetap "berpikir" panjang (ribuan token) walau `--think=false` |
   | `qwen3:8b` | 30% CPU / 70% GPU, 6 GB | ±22 detik (7,7 token/detik) | Kegedean untuk VRAM 6 GB; sempat menambah dugaan penyebab |

   Pemuatan model pertama kali ±5 detik, setelah itu tiap narasi < 2 detik.
   Model yang tidak dipakai boleh dihapus untuk menghemat disk: `ollama rm qwen3:8b qwen3:4b`.

4. Tes dari folder skill:

   ```bat
   python scripts\ai_lokal.py ollama qwen3:4b-instruct
   ```

   Harus muncul `Terhubung. Model tersedia: ...` dan satu kalimat tes.

## 2. Pakai

- Lewat menu: klik dua kali `jalankan.bat`, pilih 2 (PPT mingguan) atau 3 (PPT bulanan). Menu memakai Ollama + `qwen3:4b-instruct` secara default. Ganti di baris `set AI=` / `set MODEL=` di dalam `jalankan.bat`.
- Lewat perintah:

  ```bat
  python scripts\buat_ppt.py "G:\My Drive\LAPORAN PENGAWASAN" --mingguan 7 --ai ollama --model qwen3:4b-instruct
  ```

- LM Studio sebagai ganti Ollama: nyalakan "Local Server" di LM Studio (port 1234), lalu pakai `--ai lmstudio --model <nama model di LM Studio>`.

## 3. Tetap periksa

- Slide dengan narasi AI diberi tulisan kecil "narasi disusun AI lokal — periksa sebelum dipresentasikan".
- Angka yang ditulis AI dengan titik desimal (41.784%) otomatis diseragamkan ke format data (41,784%).
- Pemeriksaan angka hanya menangkap **angka** karangan. Kalimat penilaian (mis. "mutu beton baik") tetap harus dibaca. Prompt melarangnya, tapi model kecil kadang bandel.
- Pernyataan mutu, keselamatan, dan rekomendasi teknis tetap keputusan pengawas.

## 4. Kalau ingin "ngobrol" dengan AI lokal untuk membuat laporan

Model 4–8B kurang andal menjalankan banyak langkah sendiri (memilih file, menjalankan script, memeriksa hasil).
Karena itu skill ini dibuat **dipicu dari menu/perintah**, dan AI hanya diberi tugas sempit (narasi).
Kalau mau perintah bahasa natural ("buatkan PPT minggu 7"), pakai skill ini lewat Claude (Claude Desktop / Claude Code),
yang membaca `SKILL.md` dan menjalankan script yang sama. Data dan hasilnya tetap di laptop.
