#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Penyimpanan & deteksi progres proyek modul Laporan Fisik.
Setiap proyek menyimpan path RAB, data kontrak, konfigurasi tiap tahap, dan file Excel kerja utama
agar pengerjaan bisa dilanjutkan bertahap (MC-0 -> Kurva S -> Mingguan -> Bulanan -> CCO -> MC-100).
"""
import copy
import datetime as dt
import json
import os
import re
import shutil

KUNCI_FISIK = (
    "lengkap",
    "laporan_lengkap",
    "kurva",
    "cco",
    "masukan_mingguan",
    "masukan_bulanan",
    "masukan_harian",
    "masukan_mc100",
    "masukan_realpel",
    "generate",
    "libur",
)

URUTAN_TAHAP = (
    ("mc0", "MC-0"),
    ("kurva", "Kurva S"),
    ("mingguan", "Mingguan"),
    ("bulanan", "Bulanan"),
    ("harian", "Harian"),
    ("cco", "CCO"),
    ("realpel", "Realisasi"),
    ("mc100", "MC-100"),
)


def deteksi_tahap_excel(path):
    """Deteksi cepat tahap Laporan Fisik yang sudah ada di file Excel `path` (tanpa membuka Office)."""
    hasil = {"ada": False, "sheets": [], "tahap": []}
    if not path or not os.path.isfile(path):
        return hasil
    try:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True)
        names = list(wb.sheetnames)
        wb.close()
    except Exception:  # noqa: BLE001
        return hasil
    hasil["ada"] = True
    hasil["sheets"] = names
    up = [n.strip().upper() for n in names]
    tahap = []
    if any(u in ("MC O", "MC-0", "MC 0", "MC0", "MC.O") or u.startswith(("MC O", "MC-0")) for u in up):
        tahap.append("mc0")
    if any(u in ("TS", "TIME SCHEDULE", "KURVA S") for u in up):
        tahap.append("kurva")
    if any(u.startswith("MINGGUAN") for u in up):
        tahap.append("mingguan")
    if any(u.startswith("BULANAN") or re.match(r"^B\s*\(\d+\)$", u) for u in up):
        tahap.append("bulanan")
    if any(u.startswith("HARIAN") for u in up):
        tahap.append("harian")
    if any(u in ("CCO", "TS ADD", "SC ADD") or u.startswith("CCO ") for u in up):
        tahap.append("cco")
    if any(u.startswith("REAL") or "REALISASI" in u for u in up):
        tahap.append("realpel")
    if any(u in ("MC 100", "MC-100", "MC100") or u.startswith(("MC 100", "MC-100")) for u in up):
        tahap.append("mc100")
    hasil["tahap"] = tahap
    return hasil


def ringkas_tahap(tahap):
    """Daftar kode tahap -> string ringkas, mis. 'MC-0 · Kurva S · Mingguan'."""
    tset = set(tahap or ())
    label = [lbl for k, lbl in URUTAN_TAHAP if k in tset]
    return " · ".join(label) if label else "Belum ada"


class GudangFisik:
    """Kelola daftar proyek Laporan Fisik di <data_app>/proyek_fisik/<pid>/proyek.json."""

    def __init__(self, dir_proyek):
        self.dir_proyek = dir_proyek

    def baca(self, pid):
        try:
            with open(os.path.join(self.dir_proyek, pid, "proyek.json"), encoding="utf-8") as f:
                return json.load(f)
        except (OSError, ValueError):
            return None

    def tulis(self, pid, data):
        d = os.path.join(self.dir_proyek, pid)
        os.makedirs(d, exist_ok=True)
        data["diubah"] = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
        tmp = os.path.join(d, "proyek.json.tmp")
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        os.replace(tmp, os.path.join(d, "proyek.json"))

    def daftar(self):
        hasil = []
        if os.path.isdir(self.dir_proyek):
            for pid in os.listdir(self.dir_proyek):
                d = self.baca(pid)
                if d is None:
                    continue
                fk = d.get("file_kerja") or ""
                det = deteksi_tahap_excel(fk)
                r = d.get("riwayat") or {}
                hasil.append({
                    "id": pid,
                    "nama": d.get("nama") or pid,
                    "dibuat": d.get("dibuat", ""),
                    "diubah": d.get("diubah", ""),
                    "file_kerja": fk,
                    "file_nama": os.path.basename(fk) if fk else "",
                    "file_ada": det["ada"],
                    "tahap": det["tahap"],
                    "tahap_teks": ringkas_tahap(det["tahap"]),
                    "terakhir": (f"{r.get('laporan', '')} ({r.get('waktu', '')})" if r.get("laporan") else ""),
                })
        return sorted(hasil, key=lambda x: x["diubah"], reverse=True)

    def baru(self, nama, isi=None):
        dasar = re.sub(r"[^\w-]+", "_", nama).strip("_")[:30] or "fisik"
        pid, i = dasar, 2
        while os.path.exists(os.path.join(self.dir_proyek, pid)):
            pid, i = f"{dasar}_{i}", i + 1
        kini = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
        data = {"file_kerja": "", "lengkap": {}, "libur": []}
        data.update(copy.deepcopy(isi) if isi else {})
        data.update(nama=nama, dibuat=kini, diubah=kini)
        self.tulis(pid, data)
        return pid

    def duplikat(self, pid, nama_baru):
        d = self.baca(pid)
        if d is None:
            return None
        salin = copy.deepcopy(d)
        for k in ("dibuat", "diubah", "riwayat"):
            salin.pop(k, None)
        return self.baru(nama_baru, salin)

    def ganti_nama(self, pid, nama_baru):
        d = self.baca(pid)
        if d is None:
            return False
        d["nama"] = nama_baru
        self.tulis(pid, d)
        return True

    def hapus(self, pid):
        shutil.rmtree(os.path.join(self.dir_proyek, pid), ignore_errors=True)

    def migrasi_dari_cfg(self, cfg):
        """Pindahkan setelan Laporan Fisik lama dari gui.json ke proyek fisik pertama bila belum ada proyek."""
        ada = self.daftar()
        if ada:
            return ada[0]["id"]
        isi = {k: cfg.pop(k) for k in KUNCI_FISIK if k in cfg}
        if not isi:
            return self.baru("Proyek Fisik 1")
        leng = isi.get("lengkap") or {}
        rab = leng.get("rab") or ""
        pek = (leng.get("data") or {}).get("pekerjaan") or ""
        nama = (pek.strip()[:45] if pek.strip() else "") or (
            os.path.splitext(os.path.basename(rab))[0][:45] if rab else "Proyek Fisik 1"
        )
        calon = [
            (isi.get("kurva") or {}).get("file"),
            (isi.get("cco") or {}).get("file"),
            (isi.get("masukan_mingguan") or {}).get("file"),
            (isi.get("masukan_bulanan") or {}).get("file"),
            (isi.get("masukan_harian") or {}).get("file"),
            (isi.get("masukan_realpel") or {}).get("file"),
            (isi.get("masukan_mc100") or {}).get("file"),
        ]
        fk = next((p for p in calon if p and os.path.isfile(p)), "")
        isi["file_kerja"] = fk
        return self.baru(nama, isi)
