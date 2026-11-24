#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Sampul (cover) laporan fisik: satu sheet COVER berisi sampul laporan yang dibuat, ditumpuk ke bawah
(1 sampul = 1 halaman).

Template sheet COVER punya 6 blok master berdampingan (kolom): LAPORAN FISIK, MC 0, MC 100, TIME SCHEDULE,
LAPORAN MINGGUAN, LAPORAN BULANAN. Tiap sampul yang diminta disalin dari blok masternya ke kolom B:J,
periode (minggu/bulan ke-, tanggal) ditulis sebagai nilai (rumus FILTER/TEXTJOIN template = #NAME?),
rujukan ke Database dibekukan, lalu blok master dibuang.

Tiap sampul diberi penanda di kolom K baris pertamanya (mis. 'cover:mingguan:III', di luar area cetak) supaya
saat ditambahkan ke file yang sudah punya COVER, sampul yang sama tidak tergandakan (kantor.gabung_ke).
"""
import datetime as dt
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

SHEET = "COVER"
TINGGI = 44            # baris per sampul (1 halaman)
KOL_PENANDA = 11       # K
# jenis -> (kolom awal blok master, judul pengganti atau None)
MASTER = {"fisik": (2, None), "mc0": (12, None), "mc100": (22, None), "ts": (33, None),
          "mingguan": (43, None), "bulanan": (53, None), "addendum": (22, "ADDENDUM / CCO")}
ANGKA = ["", "SATU", "DUA", "TIGA", "EMPAT", "LIMA", "ENAM", "TUJUH", "DELAPAN", "SEMBILAN", "SEPULUH",
         "SEBELAS", "DUA BELAS", "TIGA BELAS", "EMPAT BELAS", "LIMA BELAS", "ENAM BELAS", "TUJUH BELAS",
         "DELAPAN BELAS", "SEMBILAN BELAS", "DUA PULUH", "DUA PULUH SATU", "DUA PULUH DUA", "DUA PULUH TIGA",
         "DUA PULUH EMPAT", "DUA PULUH LIMA", "DUA PULUH ENAM", "DUA PULUH TUJUH", "DUA PULUH DELAPAN",
         "DUA PULUH SEMBILAN", "TIGA PULUH"]
ROMAWI = ["", "I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII", "XIII", "XIV", "XV",
          "XVI", "XVII", "XVIII", "XIX", "XX", "XXI", "XXII", "XXIII", "XXIV", "XXV", "XXVI", "XXVII",
          "XXVIII", "XXIX", "XXX"]
BULAN = ["", "JANUARI", "FEBRUARI", "MARET", "APRIL", "MEI", "JUNI", "JULI", "AGUSTUS", "SEPTEMBER", "OKTOBER",
         "NOVEMBER", "DESEMBER"]


def tgl(d):
    if isinstance(d, str):
        d = dt.date.fromisoformat(d[:10])
    return f"{d.day:02d} {BULAN[d.month]} {d.year}"


def penanda(c):
    return f"cover:{c['jenis']}" + (f":{c['no']}" if c.get("no") else "")


def _bersih(v):
    if v is None or v == "" or (isinstance(v, (int, float)) and v == 0) or \
            (isinstance(v, str) and ("1899" in v or v.strip() in ("0", "#NAME?", "#VALUE!", "#N/A", "Hari Kalender",
                                                                   "Rp. 0.00", "Rp 0"))):
        return None
    if isinstance(v, float) and v.is_integer():
        return int(v)
    if isinstance(v, str) and v.startswith("="):
        return "'" + v
    return v


def bekukan(k, sh, r1, c1, r2, c2, lewati=()):
    """Ganti rumus (termasuk rumus array {=...}) di blok dengan nilai hasil hitungnya, kecuali baris `lewati`.
    Dipakai untuk kop & tanda tangan yang merujuk Database / nama range, supaya sheet berdiri sendiri."""
    k.hitung()
    rum = k.baca_rumus_blok(sh, r1, c1, r2, c2)
    nil = k.baca_blok(sh, r1, c1, r2, c2)
    n = 0
    for ri, (fr, vr) in enumerate(zip(rum, nil)):
        if r1 + ri in lewati:
            continue
        for ci, f in enumerate(fr):
            if isinstance(f, str) and (f.startswith("=") or f.startswith("{=")):
                k.tulis(sh, r1 + ri, c1 + ci, _bersih(vr[ci]))
                n += 1
    return n


def bangun(k, daftar, data=None, logo_opd=None, logo_konsultan=None, kop_kontraktor=None, log=print):
    """Ubah sheet COVER (template, Database sudah diisi) jadi tumpukan sampul `daftar`:
    [{jenis: fisik|mc0|mc100|ts|mingguan|bulanan|addendum, no: 'III' (mingguan/bulanan), mulai, akhir}]."""
    import laporan_lengkap as ll
    if not daftar:
        return
    awal = k.baris_terakhir(SHEET) + 10
    asli = set(k.nama_bentuk(SHEET))
    for i, c in enumerate(daftar):
        c0, judul = MASTER[c["jenis"]]
        top = awal + i * TINGGI
        k.salin_blok(SHEET, 1, c0, TINGGI, c0 + 8, SHEET, top, 2)
        if c.get("judul") or judul:
            k.tulis(SHEET, top + 12, 4, c.get("judul") or judul)
        if c["jenis"] in ("mingguan", "bulanan"):
            n = ROMAWI.index(c["no"]) if c.get("no") in ROMAWI else 0
            k.tulis(SHEET, top + 15, 6, c.get("no") or "")
            k.tulis(SHEET, top + 15, 7, f"( {ANGKA[n]} )" if 0 < n < len(ANGKA) else None)
            k.tulis(SHEET, top + 17, 4, tgl(c["mulai"]) if c.get("mulai") else None)
            k.tulis(SHEET, top + 17, 7, tgl(c["akhir"]) if c.get("akhir") else None)
        k.kosongkan(SHEET, top, 10, top + TINGGI - 1, 10)  # kolom tepi bingkai (template berisi sisa angka)
        k.tulis(SHEET, top, KOL_PENANDA, penanda(c))
    akhir = awal + len(daftar) * TINGGI - 1
    # bekukan rujukan (Database, nama range) jadi nilai
    bekukan(k, SHEET, awal, 2, akhir, 10)
    # buang blok master: gambar master dulu, lalu baris & kolom
    baru = [nm for nm in k.nama_bentuk(SHEET)]
    k.hapus_bentuk_kecuali(SHEET, [nm for nm in baru if nm not in asli] if len(set(baru)) == len(baru) else baru)
    k.hapus_baris(SHEET, 1, awal - 1)
    k.hapus_kolom(SHEET, KOL_PENANDA + 1, 80)
    k.salin_lebar_kolom(SHEET, 2, 10, SHEET, 2)
    n = len(daftar) * TINGGI
    logo = _logo_konsultan(k, len(daftar))
    data_ = data or {}
    for i in range(len(daftar)):
        top = 1 + i * TINGGI
        if not (kop_kontraktor and os.path.exists(kop_kontraktor)) and data_.get("kontraktor"):
            k.tulis(SHEET, top + 34, 3, str(data_["kontraktor"]).upper())   # kotak di bawah KONTRAKTOR PENYEDIA
        if i not in logo and data_.get("konsultan"):
            k.tulis(SHEET, top + 39, 3, str(data_["konsultan"]).upper())    # kotak di bawah KONSULTAN PENGAWAS
    k.pemisah_halaman(SHEET, [1 + i * TINGGI for i in range(len(daftar))])
    k.area_cetak(SHEET, 1, 2, n, 10)
    if data is not None:
        ll._cover(k, data, logo_opd, logo_konsultan, kop_kontraktor, log)
    log(f"  - COVER: {len(daftar)} sampul (" + ", ".join(penanda(c)[6:] for c in daftar) + ")")


def _logo_konsultan(k, n_sampul):
    """Template menaruh logo konsultan di bawah bingkai (meluber ke halaman berikut). Tempat semestinya: kotak
    di bawah 'KONSULTAN PENGAWAS :' (baris 40-42 sampul). Kembalikan {indeks sampul: nama logo}."""
    tops = [1 + i * TINGGI for i in range(n_sampul)]
    batas = [k.posisi_baris(SHEET, t) for t in tops] + [k.posisi_baris(SHEET, n_sampul * TINGGI + 1)]
    logo = {}
    for nm in k.nama_bentuk(SHEET):
        x, y, w, h = k.bentuk(SHEET, nm)
        if w < 2.5 * h:  # logo pemda (tegak) dibiarkan
            continue
        # milik sampul i bila berada di 30 % bawah sampul i (boleh sedikit melewati batasnya)
        i = next((j for j in range(n_sampul) if batas[j] + 0.7 * (batas[j + 1] - batas[j]) <= y <
                  batas[j + 1] + 0.15 * (batas[j + 1] - batas[j])), None)
        if i is not None and i not in logo:
            logo[i] = nm
    for i, nm in logo.items():
        y0, y1 = k.posisi_baris(SHEET, tops[i] + 39), k.posisi_baris(SHEET, tops[i] + 42)
        h = k.bentuk(SHEET, nm)[3]
        k.pindah_bentuk(SHEET, nm, y=y0 + max(0, (y1 - y0 - h) / 2))
    return logo
