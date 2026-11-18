# Panduan AI Lokal (offline) untuk Laporan Pengawasan

Target laptop: Intel i9 gen 11, RAM 20 GB, NVIDIA RTX 5060 (VRAM 6 GB), Windows 10/11.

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
   ollama pull qwen3:8b
   ```

   | Model | Ukuran kira-kira | Cocok untuk |
   |---|---|---|
   | `qwen3:8b` (default) | ±5 GB | Bahasa Indonesia paling rapi yang muat di VRAM 6 GB |
   | `qwen3:4b` | ±2,5 GB | Lebih cepat, kalau 8b terasa lambat atau laptop dipakai kerja lain |
   | `gemma3:4b` | ±3 GB | Alternatif, bisa juga membaca gambar |

   Model 12–14B masih bisa jalan (sebagian di RAM), tapi lambat. Untuk narasi pendek tidak perlu.

4. Tes dari folder skill:

   ```bat
   python scripts\ai_lokal.py ollama qwen3:8b
   ```

   Harus muncul `Terhubung. Model tersedia: ...` dan satu kalimat tes.

## 2. Pakai

- Lewat menu: klik dua kali `jalankan.bat`, pilih 2 (PPT mingguan) atau 3 (PPT bulanan). Menu memakai Ollama + `qwen3:8b` secara default. Ganti di baris `set AI=` / `set MODEL=` di dalam `jalankan.bat`.
- Lewat perintah:

  ```bat
  python scripts\buat_ppt.py "G:\My Drive\LAPORAN PENGAWASAN" --mingguan 7 --ai ollama --model qwen3:8b
  ```

- LM Studio sebagai ganti Ollama: nyalakan "Local Server" di LM Studio (port 1234), lalu pakai `--ai lmstudio --model <nama model di LM Studio>`.

## 3. Tetap periksa

- Slide dengan narasi AI diberi tulisan kecil "narasi disusun AI lokal — periksa sebelum dipresentasikan".
- Pemeriksaan angka hanya menangkap **angka** karangan. Kalimat penilaian (mis. "mutu beton baik") tetap harus dibaca. Prompt melarangnya, tapi model kecil kadang bandel.
- Pernyataan mutu, keselamatan, dan rekomendasi teknis tetap keputusan pengawas.

## 4. Kalau ingin "ngobrol" dengan AI lokal untuk membuat laporan

Model 4–8B kurang andal menjalankan banyak langkah sendiri (memilih file, menjalankan script, memeriksa hasil).
Karena itu skill ini dibuat **dipicu dari menu/perintah**, dan AI hanya diberi tugas sempit (narasi).
Kalau mau perintah bahasa natural ("buatkan PPT minggu 7"), pakai skill ini lewat Claude (Claude Desktop / Claude Code),
yang membaca `SKILL.md` dan menjalankan script yang sama. Data dan hasilnya tetap di laptop.
