#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Titik masuk aplikasi .exe Laporan Pengawasan (PyInstaller).

    "Civil AI Workspace.exe"                          -> buka GUI
    "Civil AI Workspace.exe" --jalankan buat_ppt ...  -> jalankan script tanpa GUI (untuk uji / otomasi)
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
import laporan_berantai  # noqa: E402,F401
import realisasi  # noqa: E402,F401
import data_fisik  # noqa: E402,F401
import analisa_sheet  # noqa: E402,F401
import sampul  # noqa: E402,F401
import mingguan  # noqa: E402,F401
import bulanan  # noqa: E402,F401
import mc100  # noqa: E402,F401
import cco  # noqa: E402,F401
import estimasi_db  # noqa: E402,F401
import estimasi_hitung  # noqa: E402,F401
import estimasi_excel  # noqa: E402,F401
import gui_estimasi  # noqa: E402,F401
import gui.tema  # noqa: E402,F401
import gui.komponen  # noqa: E402,F401
import gui.dialog_proyek  # noqa: E402,F401
import gui.dialog_fisik  # noqa: E402,F401
import gui.proyek_fisik  # noqa: E402,F401


def cek():
    """Uji kelengkapan bundel: semua library penting bisa diimpor & file bawaan ada. Kode keluar 0 = OK."""
    hasil, gagal = [], False
    modul = ["openpyxl", "docx", "pptx", "PIL", "pymupdf", "PySide6.QtCore", "PySide6.QtGui", "PySide6.QtWidgets",
             "laporan_fisik", "generate_fisik", "ahsp", "aturan_harian", "ahsp_ck", "baca_rab", "kantor",
             "laporan_lengkap", "pembaru", "jadwal", "kurva_s", "ui", "gui.tema", "gui.komponen",
             "gui.dialog_proyek", "gui.dialog_fisik", "gui.proyek_fisik", "gui.panel_fisik", "gui.editor_fisik", "gui.tabel_fisik", "gui.grafik_fisik", "gui.harian_fisik", "gui_laporan", "sampul", "mingguan",
             "bulanan", "mc100", "cco", "laporan_berantai", "realisasi", "data_fisik", "analisa_sheet", "estimasi_db",
             "estimasi_hitung", "estimasi_excel", "gui_estimasi", "openpyxl.chart", "openpyxl.formula.translate"]
    if sys.platform.startswith("win"):
        modul += ["win32com.client", "pythoncom", "pywintypes", "win32timezone"]
    for m in modul:
        try:
            __import__(m)
            hasil.append(f"OK    {m}")
        except Exception as e:
            hasil.append(f"GAGAL {m}: {e}")
            gagal = True
    for f in ("template/TEMPLATE COVER.docx", "template/TEMPLATE LAPORAN AKHIR.docx", "template/Laporan Pengawasan.xlsm",
              "template/TEMPLATE HARIAN.xlsx", "template/ahsp_ck_2025.json", "template/bank_pola_jadwal.json",
              "template/TEMPLATE LAPORAN FISIK LENGKAP.xlsx", "template/TEMPLATE COVER.xlsx",
              "src/ikon.ico", "src/ikon.png", "konfigurasi_laporan.json"):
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


def uji_mandiri():
    """Uji fungsi inti dari dalam exe TANPA Office: semua template terbaca, RAB contoh terbaca, jadwal tersusun,
    pola baris tiap laporan ketemu. Kode keluar 0 = OK. Hasil ditulis ke uji_mandiri.txt di sebelah exe."""
    import tempfile
    import traceback
    import openpyxl
    import ahsp_ck
    import jadwal as jd
    import laporan_lengkap as ll
    log, gagal = [], False

    def langkah(nama, f):
        nonlocal gagal
        try:
            hasil = f()
            log.append(f"OK    {nama}" + (f": {hasil}" if hasil not in (None, "") else ""))
        except Exception:  # noqa: BLE001
            gagal = True
            log.append(f"GAGAL {nama}\n" + traceback.format_exc())
    d = tempfile.mkdtemp(prefix="uji_")
    rab = os.path.join(d, "RAB uji.xlsx")

    def buat_rab():
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "RAB"
        ws.append(["", "PEKERJAAN", ": GEDUNG UJI"])
        ws.append([])
        ws.append(["NO", "URAIAN PEKERJAAN", "SAT", "VOLUME", "HARGA SATUAN", "JUMLAH HARGA"])
        ws.append([1, 2, 3, 4, 5, 6])
        data = [("I", "PEKERJAAN PERSIAPAN", None, None, None), (1, "Pasang papan nama", "bh", 1, 250000),
                ("II", "PEKERJAAN STRUKTUR", None, None, None), (1, "Galian tanah pondasi", "m3", 12, 95000),
                (2, "Beton kolom K-225", "m3", 3.5, 4200000), (3, "Pasang rangka atap baja ringan", "m2", 80, 260000),
                (4, "Pengecatan tembok", "m2", 120, 45000)]
        for no, ur, sat, vol, h in data:
            ws.append([no, ur, sat, vol, h, vol * h if vol else None])
        wb.save(rab)
        return rab
    langkah("buat RAB contoh", buat_rab)
    langkah("template laporan fisik (pola baris)", lambda: len(ll.pola_template()["pola"]))
    langkah("template cover (isian)", lambda: len(__import__("sampul").pola_cover()))
    for f in ("TEMPLATE HARIAN.xlsx", "Laporan Pengawasan.xlsm", "TEMPLATE COVER.docx", "TEMPLATE LAPORAN AKHIR.docx"):
        langkah(f"template {f}", lambda f=f: os.path.getsize(os.path.join(ll.SKILL_DIR, "template", f)))
    langkah("AHSP bawaan", lambda: len(ahsp_ck.muat(os.path.join(ll.SKILL_DIR, "template", "ahsp_ck_2025.json"))))
    langkah("bank pola jadwal", lambda: f"{(__import__('pola_jadwal').muat_bank() or {}).get('n_proyek', 0)} proyek")
    import baca_rab as br
    hasil = {}
    langkah("scan sheet RAB", lambda: [x["nama"] for x in br.daftar_sheet(rab)[1] if x["tabel"]])

    def baca():
        hasil["rab"] = br.baca(rab)
        return f"{len(hasil['rab']['baris'])} baris"
    langkah("baca RAB", baca)

    def jadwal():
        mg = jd.minggu_kalender("2026-06-05", 90)
        b = jd.susun(jd.baris_dari_rab(hasil["rab"]), len(mg))
        return f"{len(mg)} minggu, kumulatif akhir {jd.rencana(b, len(mg))[1][-1]}"
    langkah("jadwal otomatis", jadwal)

    def estimasi():
        import estimasi_excel as ex
        import estimasi_hitung as eh
        db = {"harga": [{"kode": "U1", "kategori": "Upah", "nama": "Pekerja", "satuan": "OH", "harga": 100000}],
              "analisa": [{"kode": "1.1", "nama": "Uji", "divisi": "", "kelompok": "", "satuan": "m2",
                           "komponen": [["U1", 0.5, "Upah", "Pekerja", "OH"]]}]}
        e = eh.Estimasi(db, {"rab": [{"uraian": "A. UJI"}, {"uraian": "item", "kode": "1.1", "volume": 10}]})
        ex.tulis(e, os.path.join(tempfile.mkdtemp(), "uji.xlsx"))
        return f"total {e.total:.0f}"
    langkah("estimasi RAB", estimasi)
    for m in ("kurva_s", "mingguan", "bulanan", "mc100", "cco", "sampul", "generate_fisik", "kantor"):
        langkah(f"modul {m}", lambda m=m: __import__(m).__name__)
    teks = "\n".join(log)
    print(teks)
    with open(os.path.join(os.path.dirname(os.path.abspath(sys.executable if getattr(sys, "frozen", False)
                                                            else __file__)), "uji_mandiri.txt"), "w",
              encoding="utf-8") as f:
        f.write(teks + "\n")
    raise SystemExit(1 if gagal else 0)


def main():
    if len(sys.argv) > 1 and sys.argv[1] == "--cek":
        cek()
    if len(sys.argv) > 1 and sys.argv[1] == "--uji":
        uji_mandiri()
    if len(sys.argv) > 2 and sys.argv[1] == "--jalankan":
        boleh = ("buat_laporan", "buat_ppt", "ai_lokal", "laporan_fisik", "laporan_lengkap", "kurva_s", "mingguan",
                 "laporan_berantai", "realisasi", "data_fisik",
                 "bulanan", "mc100", "cco", "baca_rab", "jadwal")
        modul = __import__(sys.argv[2]) if sys.argv[2] in boleh else None
        if modul is None:
            sys.exit("Pilihan: --jalankan " + " | ".join(boleh))
        sys.argv = [sys.argv[2] + ".py"] + sys.argv[3:]
        if modul is ai_lokal:
            a = sys.argv[1:] + ["", "", ""]
            raise SystemExit(ai_lokal.cek(a[0] or "ollama", a[1], a[2]))
        modul.main()
        return
    try:  # exe hasil update dari versi lama masih bernama LaporanPengawasan.exe -> ganti nama + segarkan ikon
        import pembaru
        pembaru.pindah_nama()
    except Exception:  # noqa: BLE001
        pass
    import gui_laporan
    raise SystemExit(gui_laporan.main())


if __name__ == "__main__":
    main()
