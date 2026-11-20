#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Data AHSP untuk laporan harian: koefisien tenaga & bahan per satuan pekerjaan, dan alat per pekerjaan.

File Excel (dibuat dengan buat_template(), nanti diisi lewat form GUI), sheet "AHSP":
    A Kata kunci item   — teks yang ada di uraian pekerjaan laporan fisik (mis. "Beton Cor Mutu 15 Mpa")
    B Jenis             — Tenaga / Bahan / Alat
    C Nama komponen     — mis. Pekerja, Tukang Batu, Semen Portland, Pasir Beton, Molen
    D Satuan komponen   — OH, kg, m3, zak, bh …
    E Koefisien         — per 1 satuan item (Tenaga: OH; Bahan: jumlah). Alat: jumlah unit per hari kerja.
Satu item boleh banyak baris (satu baris per komponen). Pencocokan: kata kunci terpanjang yang
terkandung di uraian item (tidak peka huruf besar).
Template diisi koefisien TENAGA acuan (aturan_harian.KOEF_ACUAN, perkiraan AHSP PUPR) untuk dikoreksi;
bahan & alat dikosongkan. File ini menimpa koefisien acuan.
"""
import os

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation


def baca(path):
    """{kata kunci (lower): {"kunci", "tenaga": {nama: koef}, "bahan": [(nama, sat, koef)], "alat": [(nama, jml)]}}"""
    if not path or not os.path.exists(path):
        return {}
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["AHSP"] if "AHSP" in wb.sheetnames else wb.worksheets[0]
    hasil = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not row[0] or not row[1] or not row[2]:
            continue
        kunci, jenis, nama = str(row[0]).strip(), str(row[1]).strip().lower(), str(row[2]).strip()
        sat = str(row[3]).strip() if len(row) > 3 and row[3] is not None else ""
        try:
            koef = float(str(row[4]).replace(",", ".")) if len(row) > 4 and row[4] not in (None, "") else None
        except ValueError:
            koef = None
        if koef is None:
            continue
        e = hasil.setdefault(kunci.lower(), {"kunci": kunci, "tenaga": {}, "bahan": [], "alat": []})
        if jenis.startswith("tenaga"):
            e["tenaga"][nama] = e["tenaga"].get(nama, 0) + koef
        elif jenis.startswith("bahan") or jenis.startswith("material"):
            e["bahan"].append((nama, sat, koef))
        elif jenis.startswith("alat"):
            e["alat"].append((nama, koef))
    return hasil


def cocok(nama_item, data):
    n = (nama_item or "").lower()
    pilih = [k for k in data if k and k in n]
    return data[max(pilih, key=len)] if pilih else None


def buat_template(path, item):
    """Template AHSP berisi daftar item pekerjaan proyek (kolom A terisi, B..E dikosongkan untuk diisi)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "AHSP"
    kepala = ["Kata kunci item", "Jenis", "Nama komponen", "Satuan", "Koefisien"]
    ws.append(kepala)
    for c in ws[1]:
        c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F3864")
        c.alignment = Alignment(horizontal="center")
    dv = DataValidation(type="list", formula1='"Tenaga,Bahan,Alat"', allow_blank=True)
    ws.add_data_validation(dv)
    sudah = set()
    import aturan_harian as ar
    for x in item:
        nama, sat = (x if isinstance(x, (tuple, list)) else (x, ""))
        nama = " ".join(str(nama).split())
        if nama.lower() in sudah:
            continue
        sudah.add(nama.lower())
        koef, _ = ar.koefisien(nama, sat)
        for tn, k in (koef or {"": None}).items():
            ws.append([nama, "Tenaga", tn or None, "OH" if tn else None, k])
            dv.add(f"B{ws.max_row}")
        for jenis in ("Bahan", "Alat"):
            ws.append([nama, jenis, None, None, None])
            dv.add(f"B{ws.max_row}")
    for kol, lb in zip("ABCDE", (60, 10, 28, 10, 12)):
        ws.column_dimensions[kol].width = lb
    ws.freeze_panes = "A2"
    pj = wb.create_sheet("Petunjuk")
    for b in (
        "Koefisien Tenaga sudah diisi angka ACUAN (perkiraan AHSP PUPR, satuan sesuai item). Koreksi sesuai AHSP",
        "kontrak / HSPK daerah. Item tanpa angka = belum ada acuan, isi sendiri (aplikasi memakai 1 tukang + 1 pekerja).",
        "Kolom A: kata kunci yang ada di uraian pekerjaan. Boleh dipersingkat (mis. 'Beton Cor Mutu 15 Mpa') agar",
        "        berlaku untuk beberapa item sekaligus. Kata kunci terpanjang yang cocok yang dipakai.",
        "Kolom B: Tenaga / Bahan / Alat. Tambahkan baris sebanyak komponen yang perlu (salin kolom A).",
        "Tenaga: koefisien OH per 1 satuan item (mis. Pekerja 1,65 OH/m3). Nama: Pekerja, Tukang Batu, Tukang Besi,",
        "        Tukang Kayu, Tukang Cat, Kepala Tukang, Mandor (sesuai baris di sheet Harian).",
        "Bahan : jumlah bahan per 1 satuan item (mis. Semen Portland 326 kg/m3). Bahan didatangkan H-1 sebelum",
        "        pekerjaan dimulai (bila H-1 hari Minggu, dimajukan ke Sabtu).",
        "Alat  : jumlah unit per hari pekerjaan berlangsung (mis. Molen 1). Bila kosong, alat dipilih otomatis",
        "        dari jenis pekerjaan.",
        "Baris dengan koefisien kosong diabaikan.",
    ):
        pj.append([b])
    pj.column_dimensions["A"].width = 110
    wb.save(path)
    return path
