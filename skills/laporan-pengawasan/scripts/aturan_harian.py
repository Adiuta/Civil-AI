#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Aturan laporan harian:
  1. Kop (data kontrak) + nama Inspector & Pelaksana diambil dari sheet MINGGUAN laporan fisik.
  2. Volume harian = volume minggu ini dibagi ke hari kerja (generate_fisik.jadwal_minggu).
  3. Jumlah tenaga = koefisien (OH per satuan) x volume hari itu, dibulatkan ke atas per jenis tenaga.
     Koefisien per item: file AHSP pengguna (bila ada) -> analisa AHSP Cipta Karya SE 30/2025 bawaan yang
     ditelusuri dari nama & harga satuan RAB (ahsp_ck.py) -> minimum 1 tukang + 1 pekerja (dicatat di "noted").
  4. Cuaca pagi & siang statis: Cerah.
  5. Alat dipilih dari jenis pekerjaan hari itu (penalaran aturan) + peralatan di analisa AHSP, jumlahnya
     mengikuti jumlah tukang/pekerja; opsional ditalar AI lokal (Ollama) — hasil AI hanya dipakai bila lolos
     validasi.
"""
import json
import math
import re

# ----------------------------------------------------------------- 3. tenaga dari koefisien AHSP
P, TB, TBS, TK, TC, KT, M = "Pekerja", "Tukang Batu", "Tukang Besi", "Tukang Kayu", "Tukang Cat", "Kepala Tukang", "Mandor"

# jenis tukang utama per kata kunci (untuk item tanpa koefisien: minimal 1 tukang + 1 pekerja)
TUKANG_UTAMA = (
    (("cat", "plamir", "kerok"), TC),
    (("besi", "baja", "rolling", "las"), TBS),
    (("kayu", "kuda", "usuk", "reng", "listplank", "lisplank", "kusen", "pintu", "jendela", "plafon", "begesting",
      "bekisting", "papan nama"), TK),
    (("bongkar", "galian", "urugan", "smkk", "pembersihan", "angkut"), None),  # cukup pekerja
)


def koefisien(nama, satuan, sumber=None):
    """(koefisien {tenaga: OH/satuan}, asal) untuk item `nama`.
    sumber: {nama item: entri} hasil generate_fisik (AHSP pengguna / analisa AHSP CK yang ditelusuri),
    atau data AHSP format sederhana (kata kunci -> entri, dicocokkan dengan ahsp.cocok)."""
    import ahsp as ah
    sumber = sumber or {}
    e = sumber.get(nama) if nama in sumber else ah.cocok(nama, sumber)
    if e and e.get("tenaga"):
        return {_baku(k): v for k, v in e["tenaga"].items()}, e.get("asal", "ahsp")
    return None, None


def _baku(nama):
    n = nama.strip().lower()
    for baku in (P, TB, TBS, TK, TC, KT, M):
        if n == baku.lower() or baku.lower() in n:
            return baku
    if n.startswith("tukang") and ("besi" in n or "las" in n):
        return TBS
    return nama.strip().title()


def tukang_utama(nama):
    n = (nama or "").lower()
    for kunci, tk in TUKANG_UTAMA:
        if any(k in n for k in kunci):
            return tk
    return TB


def tenaga_hari(pekerjaan, ahsp_data=None):
    """pekerjaan: [(nama, vol_hari, satuan, kelompok)] -> ({tenaga: orang}, {nama item tanpa koefisien})."""
    oh, tanpa = {}, set()
    for nama, vol, sat, _ in pekerjaan:
        if re.search(r"\bsmkk\b|keselamatan konstruksi", (nama or "").lower()):
            continue  # biaya SMKK bukan pekerjaan fisik
        koef, sumber = koefisien(nama, sat, ahsp_data)
        if koef:
            for t, k in koef.items():
                oh[t] = oh.get(t, 0.0) + k * (vol or 0)
        else:
            tanpa.add(nama)
            tk = tukang_utama(nama)
            if tk:
                oh[tk] = max(oh.get(tk, 0.0), 1.0)
            oh[P] = oh.get(P, 0.0) + 1.0
    # tukang & pekerja dibulatkan ke atas; kepala tukang & mandor = pengawas regu (minimal 1, dibulatkan biasa)
    orang = {t: (max(1, int(round(v))) if t in (KT, M) else int(math.ceil(v - 1e-6)))
             for t, v in oh.items() if v > 1e-6}
    if pekerjaan and any(t in orang for t in (TB, TBS, TK, TC)) and M not in orang:
        orang[M] = 1
    return orang, tanpa


# ----------------------------------------------------------------- 5. alat sesuai pekerjaan (penalaran aturan)
# (kata kunci pekerjaan, [(nama alat, satuan, dasar jumlah)])  dasar: angka tetap, atau nama tenaga
# ("Tukang Batu" = 1 per tukang batu, "Pekerja/2" = 1 per 2 pekerja)
# Pola alat dipelajari dari laporan harian Bebandem yang diisi manual (AI_LAPORAN/LAPORAN FISIK.xlsx, sheet Harian):
# nama alat & jumlah mengikuti isian itu. Jenis pekerjaan yang tidak ada di isian (keramik, galian, pipa, …)
# memakai gaya yang sama. Urutan penting: yang lebih spesifik di atas (satu kelompok alat per item).
ALAT_ATURAN = (
    (("bongkar", "pembongkaran"), [("Gergaji", "Bh", 1), ("Linggis", "Bh", 1), ("Palu", "Bh", 2)]),
    (("kerok", "pengerokan", "pengerekon"), [("Kavi", "Bh", "Pekerja"), ("Sikat Kawat", "Bh", 1)]),
    (("cat", "pengecatan", "plamir"), [("Bak Cat", "Bh", "Tukang Cat"), ("Kuas", "Bh", "Tukang Cat"),
                                       ("Kuas Roll", "Bh", "Tukang Cat")]),
    (("acian",), [("Cetok", "Bh", "Tukang Batu"), ("Kavi", "Bh", 1), ("Kuas", "Bh", 1), ("Roskam", "Bh", 1)]),
    (("keramik", "granit", "plint"), [("Cetok", "Bh", "Tukang Batu"), ("Palu Karet", "Bh", "Tukang Batu"),
                                      ("Waterpass", "Bh", 1), ("Gerinda", "Bh", 1), ("Sekop", "Bh", 1),
                                      ("Bak Adukan", "Bh", 1)]),
    (("paras", "murda", "celedu", "ornamen"), [("Sekop", "Bh", 1), ("Cangkul", "Bh", 1), ("Palu", "Bh", 1),
                                               ("Cetok", "Bh", "Tukang Batu")]),
    (("pembesian", "besi beton", "wiremesh", "weremesh", "wire mesh"),
     [("Gergaji", "Bh", 1), ("Linggis", "Bh", 1), ("Palu", "Bh", 1), ("Gerinda", "Bh", 1),
      ("Gunting Besi", "Bh", 1), ("Tang Kakatua", "Bh", "Tukang Besi")]),
    (("bekisting", "begesting"), [("Gergaji", "Bh", 1), ("Linggis", "Bh", 1), ("Palu", "Bh", "Tukang Kayu")]),
    (("rabat",), [("Bor", "Bh", 1), ("Sekop", "Bh", "Pekerja"), ("Cangkul", "Bh", 1), ("Palu", "Bh", 1),
                  ("Roskam", "Bh", 1), ("Cetok", "Bh", 2), ("Molen", "Bh", 1), ("Bak Adukan", "Bh", 1)]),
    (("beton", "cor "), [("Gergaji", "Bh", 1), ("Sekop", "Bh", 2), ("Cangkul", "Bh", 1), ("Molen", "Bh", 1),
                         ("Bak Adukan", "Bh", 1)]),
    (("pondasi batu", "batu kali", "batu kosong", "batako", "bata", "tembok", "plester", "roster"),
     [("Sekop", "Bh", 1), ("Cangkul", "Bh", 1), ("Cetok", "Bh", "Tukang Batu"), ("Roskam", "Bh", 1),
      ("Waterpass", "Bh", 1), ("Bak Adukan", "Bh", 1)]),
    (("galian", "urugan", "timbunan", "urug "), [("Linggis", "Bh", 1), ("Sekop", "Bh", "Pekerja"),
                                                 ("Cangkul", "Bh", "Pekerja")]),
    (("genteng",), [("Bor", "Bh", 1), ("Sekop", "Bh", 1), ("Cangkul", "Bh", 1), ("Palu", "Bh", 1),
                    ("Gerinda", "Bh", 1), ("Cetok", "Bh", 1)]),
    (("baja ringan", "kap baru", "kap baja", "spandek", "spandex", "kalsiplank", "listplank kalsi"),
     [("Bor", "Bh", 1), ("Palu", "Bh", 1), ("Gerinda", "Bh", 1), ("Gunting Baja", "Bh", 1)]),
    (("seng", "bubungan", "talang"), [("Gergaji", "Bh", 1), ("Bor", "Bh", 1), ("Palu", "Bh", 1), ("Gerinda", "Bh", 1),
                                      ("Gunting Baja", "Bh", 1), ("Cetok", "Bh", 1)]),
    (("kuda-kuda", "kuda kuda", "balok kayu", "ring balk", "nok kayu", "gording", "usuk", "reng", "listplank",
      "lisplank", "kusen", "plafon"),
     [("Gergaji", "Bh", 1), ("Bor", "Bh", 1), ("Palu", "Bh", "Tukang Kayu")]),
    (("pipa",), [("Gergaji Besi", "Bh", 1), ("Kunci Pipa", "Bh", 1), ("Waterpass", "Bh", 1)]),
    (("rolling door", "pintu besi", "teralis", "las"), [("Mesin Las", "Bh", 1), ("Gerinda", "Bh", 1),
                                                         ("Bor", "Bh", 1)]),
    (("papan nama",), [("Gergaji", "Bh", 1), ("Linggis", "Bh", 1), ("Palu", "Bh", 1)]),
)
ALAT_SELALU = [("Meteran 5 M", "Bh", 1)]
MAKS_BARIS_ALAT = 10


def _jumlah(dasar, orang):
    if isinstance(dasar, (int, float)):
        return int(dasar)
    nama, _, bagi = dasar.partition("/")
    n = orang.get(nama, 0)
    return max(1, int(math.ceil(n / float(bagi or 1)))) if n else 1


def alat_hari(pekerjaan, orang):
    """Penalaran aturan: alat yang dibutuhkan pekerjaan hari ini -> [(nama, jumlah, satuan)] (maks 10 baris)."""
    hasil = {}
    for nama, *_ in pekerjaan:
        n = " " + (nama or "").lower() + " "
        for kunci, alat in ALAT_ATURAN:
            if any(k in n for k in kunci):
                for an, sat, dasar in alat:
                    j = _jumlah(dasar, orang)
                    if an not in hasil or j > hasil[an][0]:
                        hasil[an] = (j, sat)
                break  # satu kelompok alat per item (yang paling cocok = urutan pertama)
    if not pekerjaan:
        return []
    daftar = [(an, j, sat) for an, sat, j in ALAT_SELALU if an not in hasil]
    daftar += [(an, j, sat) for an, (j, sat) in hasil.items()]
    return daftar[:MAKS_BARIS_ALAT]


SISTEM_ALAT = ("Kamu pengawas lapangan proyek gedung di Indonesia. Tentukan alat kerja yang benar-benar dipakai "
               "untuk pekerjaan hari ini. Jawab HANYA JSON: {\"alat\": [{\"nama\": \"...\", \"jumlah\": 1, "
               "\"satuan\": \"Bh\"}]}. Maksimal 10 alat, jumlah bilangan bulat 1-20, sesuaikan dengan jumlah tukang.")


def alat_ai(ai, pekerjaan, orang, usulan):
    """Minta AI lokal menalar alat. Kembalikan daftar tervalidasi atau None (pakai hasil aturan)."""
    if not ai or not getattr(ai, "aktif", False) or not pekerjaan:
        return None
    teks_pk = "; ".join(f"{n} ({round(v, 2)} {s})" for n, v, s, _ in pekerjaan)
    teks_org = ", ".join(f"{t} {j} org" for t, j in orang.items())
    teks_us = ", ".join(f"{a} {j} {s}" for a, j, s in usulan)
    prompt = (f"Pekerjaan hari ini: {teks_pk}.\nTenaga: {teks_org}.\n"
              f"Usulan awal (boleh dikoreksi, buang yang tidak dipakai, tambah yang kurang): {teks_us}.")
    try:
        jawab = ai.tanya(prompt, sistem=SISTEM_ALAT)
    except Exception:
        return None
    m = re.search(r"\{.*\}", jawab or "", re.S)
    if not m:
        return None
    try:
        data = json.loads(m.group(0))
    except ValueError:
        return None
    hasil = []
    for x in data.get("alat", [])[:MAKS_BARIS_ALAT]:
        nama = str(x.get("nama", "")).strip()
        try:
            j = int(round(float(x.get("jumlah", 1))))
        except (TypeError, ValueError):
            continue
        if not nama or len(nama) > 40 or not 1 <= j <= 20:
            continue
        hasil.append((nama[:1].upper() + nama[1:], j, str(x.get("satuan") or "Bh").strip()[:6] or "Bh"))
    return hasil or None


# ----------------------------------------------------------------- 1. kop dari sheet Mingguan
LABEL_KOP = {"pekerjaan": "PEKERJAAN", "lokasi": "LOKASI", "nospk": "NO. SPK", "tglspak": "TGL. SPK",
             "nilaispk": "NILAI SPK", "kontraktor": "PENYEDIA", "konsultan": "KONSULTAN"}


def kop_mingguan(wbv, txt):
    """{pekerjaan, lokasi, nospk, tglspak, nilaispk, kontraktor, konsultan, inspector, pelaksana} dari sheet
    Mingguan (sheet Mingguan terakhir, mis. 'Mingguan Add'). Nilai kosong = tidak ditemukan."""
    nama = [n for n in wbv.sheetnames if n.strip().upper().startswith("MINGGUAN") and "LAMA" not in n.upper()]
    hasil = {}
    for nm in reversed(nama):
        ws = wbv[nm]
        for r in range(1, 16):
            for c in range(1, 6):
                lb = txt(ws.cell(r, c).value).upper()
                for k, awal in LABEL_KOP.items():
                    if k not in hasil and lb.startswith(awal):
                        for cc in range(c + 1, c + 8):
                            v = ws.cell(r, cc).value
                            if v not in (None, "") and txt(v) not in (":",) and not txt(v).startswith("#"):
                                hasil[k] = v
                                break
        for r in range(max(1, ws.max_row - 60), ws.max_row + 1):
            for c in range(1, min(ws.max_column, 30) + 1):
                lb = txt(ws.cell(r, c).value).upper()
                k = {"INSPECTOR": "inspector", "PELAKSANA": "pelaksana"}.get(lb)
                if k and k not in hasil:
                    for rr in range(r - 1, max(r - 5, 0), -1):
                        v = txt(ws.cell(rr, c).value)
                        if v and not v.startswith("#"):
                            hasil[k] = v
                            break
        if len(hasil) >= 9:
            break
    return hasil


# ----------------------------------------------------------------- material: satuan beli (gaya isian lapangan)
BERAT_ISI = {"pasir": 1400.0, "split": 1350.0, "kerikil": 1350.0, "koral": 1350.0, "batu pecah": 1350.0}
KONVERSI_DIPAKAI = ("Semen Portland kg → sak 50 kg; pasir kg → m3 (1.400 kg/m3); batu split/kerikil kg → m3 "
                    "(1.350 kg/m3); air tidak dicatat; satuan hitung (sak, btg, lbr, buah) dibulatkan ke atas, "
                    "m3 ke atas per 0,5 m3.")


def _atas(x, langkah):
    return math.ceil(x / langkah - 1e-9) * langkah


def satuan_beli(nama, sat, jml):
    """Jumlah bahan AHSP -> (nama, satuan beli, jumlah dibulatkan) seperti ditulis di lapangan; None = tidak dicatat."""
    n = " ".join(str(nama).split())
    nl, s = n.lower(), str(sat or "").strip().lower()
    if nl == "air" or nl.startswith("air ") or (s in ("liter", "ltr", "l") and "air" in nl.split()):
        return None
    if ("semen portland" in nl or re.search(r"\bpc\b", nl)) and "warna" not in nl and s == "kg":
        return n, "sak", int(_atas(jml / 50.0, 1))
    for kunci, bi in BERAT_ISI.items():
        if kunci in nl and s == "kg":
            return n, "m3", round(_atas(jml / bi, 0.5), 1)
    if s == "m3":
        return n, "m3", round(_atas(jml, 0.5 if jml >= 0.5 else 0.1), 1)
    if s in ("sak", "zak", "btg", "batang", "lbr", "lembar", "buah", "bh", "biji", "set", "roll", "unit", "pcs",
             "dus", "pail", "kaleng", "titik", "keping"):
        return n, s, int(_atas(jml, 1))
    if s in ("kg", "liter", "ltr", "m2", "m1", "m'", "m"):
        return n, s, round(_atas(jml, 0.5 if jml >= 2 else 0.1), 1)
    return n, s, round(jml, 2)
