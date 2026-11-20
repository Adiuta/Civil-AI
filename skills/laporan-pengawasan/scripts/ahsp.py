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
Template diisi koefisien dari analisa AHSP Cipta Karya SE 30/2025 yang ditelusuri untuk tiap item (kolom F =
kode analisa, G = catatan) supaya tinggal dikoreksi. File ini menimpa analisa bawaan.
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


def buat_template(path, item, telusur=None):
    """Template AHSP: satu blok baris per item pekerjaan proyek. Bila `telusur` ({nama: hasil ahsp_ck.telusur_paket})
    diberikan, koefisien tenaga/bahan/alat diisi dari analisa yang ditelusuri (kolom F kode, G catatan)."""
    telusur = telusur or {}
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "AHSP"
    kepala = ["Kata kunci item", "Jenis", "Nama komponen", "Satuan", "Koefisien", "Kode analisa", "Catatan"]
    ws.append(kepala)
    for c in ws[1]:
        c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F3864")
        c.alignment = Alignment(horizontal="center")
    dv = DataValidation(type="list", formula1='"Tenaga,Bahan,Alat"', allow_blank=True)
    ws.add_data_validation(dv)
    kuning = PatternFill("solid", fgColor="FFF2CC")
    sudah = set()
    for x in item:
        nama, _ = (x if isinstance(x, (tuple, list)) else (x, ""))
        nama_asli = nama
        nama = " ".join(str(nama).split())
        if nama.lower() in sudah:
            continue
        sudah.add(nama.lower())
        t = telusur.get(nama_asli) or telusur.get(nama) or {}
        kode = t.get("kode", "")
        ket = (t.get("status", "") + (": " + t["uraian"][:80] if t.get("uraian") else "")) if t else ""
        baris = []
        if t.get("dipakai"):
            baris += [("Tenaga", n, "OH", k) for n, k in t["tenaga"].items()]
            baris += [("Bahan", n, sat, k) for n, sat, k in t["bahan"]]
            baris += [("Alat", n, sat, k) for n, sat, k in t["alat"]]
        for jenis in ("Tenaga", "Bahan", "Alat"):
            if not any(b[0] == jenis for b in baris):
                baris.append((jenis, None, None, None))
        for i, (jenis, n, sat, k) in enumerate(baris):
            ws.append([nama, jenis, n, sat, k, kode if i == 0 else None, ket if i == 0 else None])
            dv.add(f"B{ws.max_row}")
            if t and t.get("status") != "Cocok":
                for c in ws[ws.max_row]:
                    c.fill = kuning
    for kol, lb in zip("ABCDEFG", (60, 10, 34, 10, 12, 14, 70)):
        ws.column_dimensions[kol].width = lb
    ws.freeze_panes = "A2"
    pj = wb.create_sheet("Petunjuk")
    for b in (
        "Koefisien terisi dari analisa AHSP Cipta Karya SE Bina Konstruksi No. 30/2025 yang ditelusuri dari nama &",
        "harga satuan RAB tiap item (kolom F = kode analisa). Baris KUNING = penelusuran belum pasti / tidak ditemukan:",
        "periksa & isi sesuai AHSP kontrak.",
        "Kolom A: kata kunci yang ada di uraian pekerjaan. Boleh dipersingkat agar berlaku untuk beberapa item.",
        "Kolom B: Tenaga / Bahan / Alat. Tambahkan baris sebanyak komponen yang perlu (salin kolom A).",
        "Tenaga: koefisien OH per 1 satuan item. Nama: Pekerja, Tukang Batu, Tukang Besi, Tukang Kayu, Tukang Cat,",
        "        Kepala Tukang, Mandor (tukang lain boleh, mis. Tukang Las — barisnya ditambahkan di laporan harian).",
        "Bahan : jumlah bahan per 1 satuan item. Bahan didatangkan H-1 sebelum pekerjaan dimulai (bukan Minggu/libur).",
        "Alat  : nama alat yang dipakai (koefisien diabaikan untuk jumlah unit).",
        "Baris dengan koefisien kosong diabaikan. Item yang ada di file ini menimpa analisa bawaan.",
    ):
        pj.append([b])
    pj.column_dimensions["A"].width = 110
    wb.save(path)
    return path
