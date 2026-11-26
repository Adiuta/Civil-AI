#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Sheet 'Analisa' di file laporan fisik: koefisien TENAGA, BAHAN & ALAT tiap item RAB, disusun saat Buat MC-0 dan
dipakai Laporan Harian (memecah volume harian jadi kebutuhan tukang/pekerja & bahan).

Sumber koefisien tiap item (urut prioritas):
  1. analisa di file RAB sendiri  — rujukan rumus harga satuan ke sheet analisa / rekap analisa
  2. file analisa yang dipilih di form MC-0 (format AHSP Cipta Karya) — item yang tertelusur saat Scan RAB
  3. AHSP Cipta Karya 2025 bawaan — ditelusuri dari nama + satuan + harga satuan
  tidak ketemu -> item tanpa koefisien (Laporan Harian: minimum 1 tukang + 1 pekerja).

Isi sheet boleh dikoreksi / ditambah di Excel: baris komponen = kolom C 'Tenaga' / 'Bahan' / 'Alat',
D uraian, E satuan, F koefisien, di bawah baris item (kolom A = kunci item, jangan diubah).
"""
import os
import re

SHEET = "Analisa"
PENANDA = "analisa:v1"
JENIS = (("tenaga", "Tenaga"), ("bahan", "Bahan"), ("alat", "Alat"))


def _t(v):
    return " ".join(str(v).split()) if v is not None else ""


def kunci_item(b):
    """Nama item seperti yang dibaca Laporan Harian dari sheet Mingguan (sub-item: 'Induk - Sub')."""
    import buat_laporan as bl
    if b["jenis"] == "subitem":
        return bl.nama_item("-", b["uraian"], b.get("induk"))
    return _t(b["uraian"])


def _blok_rab(path):
    """Analisa yang ada di file RAB sendiri: {(sheet, baris judul): analisa}, urut per sheet."""
    import ahsp_ck as ck
    try:
        data = ck.baca_workbook(path)
    except Exception:  # noqa: BLE001
        return {}, {}
    per_sheet = {}
    for kode, a in data.items():
        per_sheet.setdefault(a.get("sheet", ""), []).append((a.get("baris") or 0, kode, a))
    for v in per_sheet.values():
        v.sort(key=lambda x: x[0])
    return data, per_sheet


def susun(rab, data_ahsp=None, log=print):
    """[{r, no, uraian, sat, kunci, sumber, tenaga[(n, sat, k)], bahan[...], alat[...]}] untuk tiap item RAB."""
    import ahsp_ck as ck
    bawaan = None
    data_rab, per_sheet = _blok_rab(rab["path"]) if rab.get("ada_sheet_analisa") else ({}, {})
    hasil, hit = [], {"RAB": 0, "file analisa": 0, "AHSP bawaan": 0, "tanpa": 0}
    for b in rab["baris"]:
        if b["jenis"] not in ("item", "subitem"):
            continue
        e = {"r": b["r"], "no": b.get("no") or "", "uraian": b["uraian"], "sat": b.get("sat") or "",
             "kunci": kunci_item(b), "sumber": "", "tenaga": [], "bahan": [], "alat": []}
        a, asal = None, ""
        if ck.NON_FISIK.search(b["uraian"]):
            e["sumber"] = "non-fisik (biaya): tanpa tenaga / bahan"
            hasil.append(e)
            continue
        if b.get("status") == "analisa" and data_rab:
            m = re.match(r"^'?([^'!]+)'?!\$?[A-Z]+\$?(\d+)$", b.get("ket") or "")
            if b.get("kode") and b["kode"] in data_rab:
                a = data_rab[b["kode"]]
            elif m and m.group(1) in per_sheet:
                rr = int(m.group(2))
                calon = [x for x in per_sheet[m.group(1)] if x[0] <= rr]
                a = calon[-1][2] if calon else None
            asal = "RAB"
        elif b.get("status") == "ahsp" and data_ahsp and b.get("kode") in data_ahsp:
            a, asal = data_ahsp[b["kode"]], "file analisa"
        beda_sat = ""
        if a is not None and asal != "RAB" and ck.norm_sat(b.get("sat") or "") != ck.norm_sat(a.get("satuan") or ""):
            # satuan item beda dengan satuan analisa (mis. ls vs m3): koefisien bisa salah besar -> tidak dipakai
            beda_sat = f"satuan beda dengan {a.get('kode') or ''} {_t(a.get('uraian'))[:40]} ({a.get('satuan')}); "
            a = None
        if a is None:
            if bawaan is None:
                bawaan = ck.muat(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "template",
                                              "ahsp_ck_2025.json"))
            c = ck.telusuri(b["uraian"], b.get("sat") or "", b.get("harga"), bawaan)
            if c and ck.status(c[0]) != "Tidak ditemukan" and c[0].get("satuan_cocok"):
                a, asal = c[0]["analisa"], "AHSP bawaan"
                a = dict(a, kode=c[0]["kode"])
        if a:
            e["sumber"] = f"{asal}: {a.get('kode') or ''} {_t(a.get('uraian'))[:70]}".strip()
            for k, _ in JENIS:
                e[k] = [(_t(n), _t(s), float(v)) for n, s, v in (a.get(k) or []) if isinstance(v, (int, float))]
            hit[asal] += 1
        else:
            e["sumber"] = beda_sat + "tidak ada analisa (Laporan Harian: minimum 1 tukang + 1 pekerja)"
            hit["tanpa"] += 1
        hasil.append(e)
    log("  - sheet Analisa: " + ", ".join(f"{k} {v}" for k, v in hit.items() if v) + " item")
    return hasil


def tulis(k, entri, sebelum=None):
    """Buat / ganti sheet 'Analisa' di workbook yang sedang dibuka (kantor)."""
    if SHEET in k.sheets():
        k.hapus_sheet(SHEET)
    k.tambah_sheet(SHEET, sebelum)
    k.tulis(SHEET, 1, 1, PENANDA)
    k.gaya_teks(SHEET, 1, 1, ukuran=1, warna_hex="FFFFFF")
    k.tulis(SHEET, 1, 2, "ANALISA KOEFISIEN TENAGA, BAHAN & ALAT PER ITEM (dipakai Laporan Harian)")
    k.gaya_teks(SHEET, 1, 2, ukuran=12, tebal=True)
    k.tulis(SHEET, 2, 2, "Koefisien boleh dikoreksi / ditambah: baris komponen di bawah item — kolom C Tenaga / "
                         "Bahan / Alat, D uraian, E satuan, F koefisien per 1 satuan item. Kolom A jangan diubah.")
    k.tulis_baris(SHEET, 4, 1, [None, "No", "Jenis", "Uraian", "Satuan", "Koefisien", "Sumber analisa"])
    for c in range(2, 8):
        k.gaya_teks(SHEET, 4, c, tebal=True, rata="tengah")
    r = 5
    for e in entri:
        k.tulis_baris(SHEET, r, 1, [e["kunci"], e["no"] or None, None, e["uraian"], e["sat"] or None, None,
                                    e["sumber"]])
        k.gaya_teks(SHEET, r, 4, tebal=True)
        r += 1
        for kj, label in JENIS:
            for n, s, v in e[kj]:
                k.tulis_baris(SHEET, r, 1, [None, None, label, n, s or None, v, None])
                r += 1
        r += 1
    for c, w in ((1, 2), (2, 9), (3, 9), (4, 55), (5, 8), (6, 11), (7, 60)):
        k.lebar_kolom(SHEET, c, w)
    k.tampilkan_kolom(SHEET, 1, 1)
    return r


def baca(wbv):
    """Sheet 'Analisa' (openpyxl, data_only) -> {kunci normal: {"tenaga": [...], "bahan": [...], "alat": [...],
    "sumber", "uraian"}}; None bila sheet tidak ada / bukan format ini."""
    nama = next((n for n in wbv.sheetnames if n.strip().upper() == SHEET.upper()), None)
    if not nama or _t(wbv[nama].cell(1, 1).value) != PENANDA:
        return None
    ws = wbv[nama]
    hasil, cur = {}, None
    peta = {lb.upper(): kj for kj, lb in JENIS}
    for row in ws.iter_rows(min_row=5, max_col=7, values_only=True):
        a, _, c, d, e, f, g = (list(row) + [None] * 7)[:7]
        if _t(a):
            cur = {"uraian": _t(d), "sat": _t(e), "sumber": _t(g), "tenaga": [], "bahan": [], "alat": []}
            hasil[normal(a)] = cur
        elif cur is not None and _t(c).upper() in peta and _t(d) and isinstance(f, (int, float)):
            cur[peta[_t(c).upper()]].append((_t(d), _t(e), float(f)))
    return hasil


def normal(s):
    return re.sub(r"[^a-z0-9]+", " ", _t(s).lower()).strip()
