#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Titik masuk aplikasi .exe Laporan Pengawasan (PyInstaller).

    LaporanPengawasan.exe                          -> buka GUI
    LaporanPengawasan.exe --jalankan buat_ppt ...  -> jalankan script tanpa GUI (untuk uji / otomasi)
"""
import os
import sys

if getattr(sys, "frozen", False):
    sys.path.insert(0, getattr(sys, "_MEIPASS", os.path.dirname(sys.executable)))
else:
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

# impor eksplisit supaya PyInstaller ikut membungkus semua modul
import ai_lokal  # noqa: E402,F401
import buat_laporan  # noqa: E402,F401
import buat_ppt  # noqa: E402,F401
import laporan_fisik  # noqa: E402,F401
import generate_fisik  # noqa: E402,F401
import ahsp  # noqa: E402,F401
import aturan_harian  # noqa: E402,F401
import ahsp_ck  # noqa: E402,F401
import baca_rab  # noqa: E402,F401
import kantor  # noqa: E402,F401
import bersihkan_xlsx  # noqa: E402,F401
import laporan_lengkap  # noqa: E402,F401
import pembaru  # noqa: E402,F401
import jadwal  # noqa: E402,F401
import kurva_s  # noqa: E402,F401
import sampul  # noqa: E402,F401
import mingguan  # noqa: E402,F401
import bulanan  # noqa: E402,F401
import mc100  # noqa: E402,F401
import cco  # noqa: E402,F401


def cek():
    """Uji kelengkapan bundel: semua library penting bisa diimpor & file bawaan ada. Kode keluar 0 = OK."""
    hasil, gagal = [], False
    modul = ["openpyxl", "docx", "pptx", "PIL", "pymupdf", "tkinter", "laporan_fisik", "generate_fisik", "ahsp", "aturan_harian", "ahsp_ck", "baca_rab", "kantor", "laporan_lengkap", "pembaru", "jadwal", "kurva_s", "sampul", "mingguan", "bulanan", "mc100", "cco",
             "openpyxl.chart", "openpyxl.formula.translate"]
    if sys.platform.startswith("win"):
        modul += ["win32com.client", "pythoncom"]
    for m in modul:
        try:
            __import__(m)
            hasil.append(f"OK    {m}")
        except Exception as e:
            hasil.append(f"GAGAL {m}: {e}")
            gagal = True
    for f in ("template/TEMPLATE COVER.docx", "template/TEMPLATE LAPORAN AKHIR.docx", "template/Laporan Pengawasan.xlsm",
              "template/TEMPLATE HARIAN.xlsx", "template/ahsp_ck_2025.json",
              "template/TEMPLATE LAPORAN FISIK LENGKAP.xlsx",
              "src/logo_perusahaan.png", "konfigurasi_laporan.json"):
        ada = os.path.exists(os.path.join(buat_laporan.SKILL_DIR, f))
        hasil.append(f"{'OK   ' if ada else 'GAGAL'} {f}")
        gagal |= not ada
    teks = "\n".join(hasil)
    try:
        print(teks)
    except Exception:
        pass
    with open(os.path.join(os.path.dirname(os.path.abspath(sys.executable if getattr(sys, "frozen", False) else __file__)),
                           "cek_bundel.txt"), "w", encoding="utf-8") as f:
        f.write(teks + "\n")
    raise SystemExit(1 if gagal else 0)


def main():
    if len(sys.argv) > 1 and sys.argv[1] == "--cek":
        cek()
    if len(sys.argv) > 2 and sys.argv[1] == "--jalankan":
        modul = {"buat_laporan": buat_laporan, "buat_ppt": buat_ppt, "ai_lokal": ai_lokal,
                 "laporan_fisik": laporan_fisik}.get(sys.argv[2])
        if modul is None:
            sys.exit("Pilihan: --jalankan buat_laporan | buat_ppt | laporan_fisik | ai_lokal")
        sys.argv = [sys.argv[2] + ".py"] + sys.argv[3:]
        if modul is ai_lokal:
            a = sys.argv[1:] + ["", "", ""]
            raise SystemExit(ai_lokal.cek(a[0] or "ollama", a[1], a[2]))
        modul.main()
        return
    import gui_laporan
    gui_laporan.App().mainloop()


if __name__ == "__main__":
    main()
