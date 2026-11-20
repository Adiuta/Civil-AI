#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Aturan laporan harian:
  1. Kop (data kontrak) + nama Inspector & Pelaksana diambil dari sheet MINGGUAN laporan fisik.
  2. Volume harian = volume minggu ini dibagi ke hari kerja (generate_fisik.jadwal_minggu).
  3. Jumlah tenaga = koefisien (OH per satuan) x volume hari itu, dibulatkan ke atas per jenis tenaga.
     Koefisien: file AHSP pengguna (bila ada) -> koefisien acuan bawaan di bawah -> perkiraan minimum.
  4. Cuaca pagi & siang statis: Cerah.
  5. Alat dipilih dari jenis pekerjaan hari itu (penalaran aturan), jumlahnya mengikuti jumlah tukang/pekerja;
     opsional diperiksa/ditentukan AI lokal (Ollama) — hasil AI hanya dipakai bila lolos validasi.

KOEFISIEN ACUAN di bawah adalah perkiraan dari AHSP bidang Cipta Karya (SNI/Permen PUPR) untuk pekerjaan
manual umum. Angka ini BUKAN pengganti AHSP kontrak: periksa & timpa lewat file AHSP (tombol "Buat template"
di GUI menulis semua item paket beserta koefisien acuan ini supaya tinggal dikoreksi).
"""
import json
import math
import re

# ----------------------------------------------------------------- 3. koefisien tenaga acuan (OH / satuan)
P, TB, TBS, TK, TC, KT, M = "Pekerja", "Tukang Batu", "Tukang Besi", "Tukang Kayu", "Tukang Cat", "Kepala Tukang", "Mandor"


def _k(p=0, tb=0, tbs=0, tk=0, tc=0, kt=0, m=0):
    return {n: v for n, v in ((P, p), (TB, tb), (TBS, tbs), (TK, tk), (TC, tc), (KT, kt), (M, m)) if v}


# (kata kunci (semua harus ada, salah satu dari tuple boleh), satuan acuan, koefisien, nama acuan)
# urutan penting: yang lebih spesifik di atas.
KOEF_ACUAN = (
    (("bongkar", "pembongkaran"), "m2", _k(p=0.1, m=0.005), "Pembongkaran"),
    (("kerok", "pengerokan", "pengerekon"), "m2", _k(p=0.04, tc=0.02, kt=0.002, m=0.002), "Mengerok cat lama"),
    (("cat", "pengecatan", "plamir"), "m2", _k(p=0.02, tc=0.063, kt=0.0063, m=0.0025), "Pengecatan bidang baru"),
    (("plint",), "m1", _k(p=0.09, tb=0.09, kt=0.009, m=0.0045), "Plint keramik"),
    (("keramik", "granit"), "m2", _k(p=0.7, tb=0.35, kt=0.035, m=0.035), "Pasangan lantai keramik"),
    (("plester", "plesteran"), "m2", _k(p=0.3, tb=0.15, kt=0.015, m=0.015), "Plesteran tebal 15 mm"),
    (("acian",), "m2", _k(p=0.2, tb=0.1, kt=0.01, m=0.01), "Acian"),
    (("wiremesh", "weremesh", "wire mesh"), "kg", _k(p=0.007, tbs=0.007, kt=0.0007, m=0.0004), "Pembesian wiremesh"),
    (("pembesian", "besi beton", "besi polos", "besi ulir"), "kg", _k(p=0.007, tbs=0.007, kt=0.0007, m=0.0004),
     "Pembesian dengan besi polos/ulir"),
    (("bekisting", "begesting"), "m2", _k(p=0.33, tk=0.33, kt=0.033, m=0.033), "Bekisting (kolom/balok/sloof)"),
    (("beton", "cor ", "rabat"), "m3", _k(p=1.65, tb=0.275, kt=0.028, m=0.083), "Beton mutu fc' (manual)"),
    (("galian",), "m3", _k(p=0.75, m=0.025), "Galian tanah biasa sedalam ≤ 1 m"),
    (("urugan pasir", "urug pasir", "pasir urug"), "m3", _k(p=0.3, m=0.01), "Urugan pasir"),
    (("urugan", "timbunan", "urug "), "m3", _k(p=0.5, m=0.017), "Urugan tanah kembali / timbunan"),
    (("pondasi batu", "pasangan batu kali", "pas. batu kali", "pasang batu kali", "batu kali"), "m3",
     _k(p=1.5, tb=0.6, kt=0.06, m=0.075), "Pasangan pondasi batu kali"),
    (("batako", "bata ringan", "hebel"), "m2", _k(p=0.3, tb=0.1, kt=0.01, m=0.015), "Pasangan dinding batako"),
    (("bata", "tembok"), "m2", _k(p=0.3, tb=0.1, kt=0.01, m=0.015), "Pasangan dinding bata merah"),
    (("baja ringan", "kap baru", "kap baja"), "m2", _k(p=0.05, tbs=0.1, kt=0.01, m=0.003),
     "Rangka atap baja ringan"),
    (("kuda-kuda", "kuda kuda", "balok kayu", "ring balk", "nok kayu", "gording"), "m3",
     _k(p=4.0, tk=12.0, kt=1.2, m=0.2), "Konstruksi kuda-kuda / balok kayu"),
    (("usuk", "reng"), "m2", _k(p=0.1, tk=0.1, kt=0.01, m=0.005), "Pasang usuk & reng"),
    (("listplank", "lisplank"), "m1", _k(p=0.1, tk=0.2, kt=0.02, m=0.005), "Pasang listplank"),
    (("genteng",), "m2", _k(p=0.15, tk=0.075, kt=0.0075, m=0.0075), "Penutup atap genteng"),
    (("bubungan", "nok "), "m1", _k(p=0.15, tb=0.1, kt=0.01, m=0.008), "Bubungan"),
    (("seng", "spandek", "spandex", "atap metal"), "m2", _k(p=0.06, tk=0.06, kt=0.006, m=0.003),
     "Penutup atap seng / spandek"),
    (("pipa",), "m1", _k(p=0.081, tb=0.135, kt=0.0135, m=0.004), "Pasang pipa PVC"),
    (("rolling door", "pintu besi", "teralis"), "m2", _k(p=0.3, tbs=0.3, kt=0.03, m=0.015),
     "Pasang pintu / rolling door besi"),
    (("kusen", "pintu", "jendela"), "m2", _k(p=0.3, tk=0.3, kt=0.03, m=0.015), "Pasang kusen / daun pintu"),
    (("plafon", "plafond", "gypsum"), "m2", _k(p=0.1, tk=0.15, kt=0.015, m=0.005), "Pasang plafon"),
)

# jenis tukang utama per kata kunci (untuk item tanpa koefisien: minimal 1 tukang + 1 pekerja)
TUKANG_UTAMA = (
    (("cat", "plamir", "kerok"), TC),
    (("besi", "baja", "rolling", "las"), TBS),
    (("kayu", "kuda", "usuk", "reng", "listplank", "lisplank", "kusen", "pintu", "jendela", "plafon", "begesting",
      "bekisting", "papan nama"), TK),
    (("bongkar", "galian", "urugan", "smkk", "pembersihan", "angkut"), None),  # cukup pekerja
)


def koefisien(nama, satuan, ahsp_data=None):
    """(koefisien {tenaga: OH/satuan}, sumber) — sumber: 'ahsp', 'acuan', atau None."""
    import ahsp as ah
    e = ah.cocok(nama, ahsp_data or {})
    if e and e["tenaga"]:
        return {_baku(k): v for k, v in e["tenaga"].items()}, "ahsp"
    n = " " + " ".join((nama or "").lower().replace("-", " - ").split()) + " "
    sat = (satuan or "").strip().lower().replace("'", "").replace("m¹", "m1").replace("m²", "m2").replace("m³", "m3")
    sat = {"m": "m1", "ml": "m1", "m'": "m1"}.get(sat, sat)
    for kunci, sat_acuan, koef, _ in KOEF_ACUAN:
        if any(k in n for k in kunci) and (not sat or sat == sat_acuan):
            return dict(koef), "acuan"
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
ALAT_ATURAN = (
    (("bongkar", "pembongkaran"), [("Linggis", "Bh", 2), ("Palu godam", "Bh", 1), ("Tangga", "Bh", 2),
                                   ("Gerobak dorong", "Bh", 1)]),
    (("kerok", "pengerokan", "pengerekon"), [("Kape / scraper", "Bh", "Pekerja"), ("Amplas & sikat kawat", "Set", 1),
                                             ("Tangga", "Bh", 1)]),
    (("cat", "pengecatan", "plamir"), [("Kuas & roller cat", "Set", "Tukang Cat"), ("Bak cat", "Bh", "Tukang Cat"),
                                       ("Tangga", "Bh", "Tukang Cat/2"), ("Scaffolding", "Set", 1)]),
    (("keramik", "granit", "plint"), [("Mesin potong keramik", "Unit", 1), ("Cetok / sendok spesi", "Bh", "Tukang Batu"),
                                      ("Palu karet", "Bh", "Tukang Batu"), ("Waterpass", "Bh", 1),
                                      ("Bak adukan", "Bh", 1), ("Ember", "Bh", "Pekerja/2")]),
    (("pondasi batu", "batu kali", "batako", "bata", "tembok", "plester", "acian"),
     [("Cetok / sendok spesi", "Bh", "Tukang Batu"), ("Bak adukan", "Bh", "Tukang Batu/2"),
      ("Sekop", "Bh", "Pekerja/2"), ("Cangkul", "Bh", "Pekerja/2"), ("Ember", "Bh", "Pekerja/2"),
      ("Waterpass", "Bh", 1), ("Jidar / roskam", "Bh", "Tukang Batu"), ("Benang & unting-unting", "Set", 1)]),
    (("pembesian", "besi beton", "wiremesh", "weremesh", "wire mesh"),
     [("Bar cutter / gunting besi", "Bh", 1), ("Bar bender", "Bh", 1), ("Gerinda potong", "Unit", 1),
      ("Tang / kakatua", "Bh", "Tukang Besi")]),
    (("bekisting", "begesting"), [("Gergaji kayu", "Bh", "Tukang Kayu"), ("Palu", "Bh", "Tukang Kayu"),
                                  ("Waterpass", "Bh", 1)]),
    (("beton", "cor ", "rabat"), [("Molen (concrete mixer)", "Unit", 1), ("Vibrator beton", "Unit", 1),
                                 ("Sekop", "Bh", "Pekerja/2"), ("Ember cor", "Bh", "Pekerja/2"),
                                 ("Gerobak dorong", "Bh", "Pekerja/3"), ("Jidar / roskam", "Bh", "Tukang Batu")]),
    (("galian", "urugan", "timbunan", "urug "), [("Cangkul", "Bh", "Pekerja"), ("Sekop", "Bh", "Pekerja/2"),
                                                 ("Linggis", "Bh", 1), ("Gerobak dorong", "Bh", "Pekerja/3"),
                                                 ("Stamper / timbris", "Bh", 1)]),
    (("baja ringan", "kap baru", "kap baja"), [("Bor listrik + mata screw", "Unit", "Tukang Besi"),
                                               ("Gerinda potong", "Unit", 1), ("Gunting baja", "Bh", 1),
                                               ("Tangga", "Bh", 2), ("Waterpass", "Bh", 1)]),
    (("kuda-kuda", "kuda kuda", "balok kayu", "ring balk", "nok kayu", "gording", "usuk", "reng", "listplank",
      "lisplank", "kusen", "plafon"),
     [("Gergaji kayu", "Bh", "Tukang Kayu"), ("Palu", "Bh", "Tukang Kayu"), ("Bor listrik", "Unit", 1),
      ("Pahat kayu", "Bh", 1), ("Tangga", "Bh", 2)]),
    (("genteng", "seng", "spandek", "spandex", "atap", "bubungan"),
     [("Tangga", "Bh", 2), ("Bor listrik + mata screw", "Unit", 1), ("Palu", "Bh", 1), ("Tali / katrol", "Set", 1)]),
    (("pipa",), [("Gergaji besi", "Bh", 1), ("Kunci pipa", "Bh", 1), ("Waterpass", "Bh", 1)]),
    (("rolling door", "pintu besi", "teralis", "las"), [("Mesin las", "Unit", 1), ("Gerinda", "Unit", 1),
                                                         ("Bor listrik", "Unit", 1), ("Tangga", "Bh", 1)]),
    (("papan nama",), [("Palu", "Bh", 1), ("Bor listrik", "Unit", 1), ("Cangkul", "Bh", 1)]),
)
ALAT_SELALU = [("Meteran", "Bh", 1)]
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
