#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
RAB penawaran / laporan <-> RAB PERENCANAAN (file analisa): item dicocokkan per baris (urutan + uraian, satuan harus
sama), lalu rujukan harga satuan perencanaan diikuti ke sheet analisanya -> koefisien tenaga / bahan / alat.
  - hubungkan_perencanaan(rab, path): status analisa tiap item RAB saat Scan RAB (form Buat MC-0)
  - peta_perencanaan(items, path)   : item Laporan Mingguan -> analisa (Laporan Harian & sheet Breakdown Analisa)
"""
import os
import re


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


def _analisa_baris(b, data, per_sheet):
    """Analisa yang dirujuk harga satuan baris RAB `b` (status 'analisa': kode rekap / rujukan 'Sheet!G123')."""
    if b.get("status") != "analisa" or not data:
        return None
    if b.get("kode") and b["kode"] in data:
        return data[b["kode"]]
    m = re.match(r"^'?([^'!]+)'?!\$?[A-Z]+\$?(\d+)\b", (b.get("ket") or "").split(";")[0].strip())
    if m and m.group(1) in per_sheet:
        rr = int(m.group(2))
        calon = [x for x in per_sheet[m.group(1)] if x[0] <= rr]
        return calon[-1][2] if calon else None
    return None


def hubungkan_perencanaan(rab, path, sheet=None, log=print):
    """RAB penawaran (harga tender, sering diketik) <-> RAB PERENCANAAN (file analisa: harga satuan ber-link ke sheet
    analisa). Item penawaran dipasangkan ke item perencanaan yang sama (urutan + uraian, satuan harus sama), lalu
    rujukan harga perencanaan diikuti ke analisanya. Item yang terpasang: status 'analisa', b['_analisa'] = analisa.
    -> jumlah item terpasang, atau None bila file bukan RAB perencanaan (tanpa tabel RAB / tanpa sheet analisa)."""
    import ahsp_ck as ck
    import baca_rab as br
    import jadwal as jd
    try:
        ren = br.baca(path, sheet=sheet or None)
    except BaseException:  # noqa: BLE001  (bukan workbook RAB, mis. file AHSP Cipta Karya)
        return None
    if not ren.get("ada_sheet_analisa"):
        return None
    data, per_sheet = _blok_rab(path)
    pen = [b for b in rab["baris"] if b["jenis"] in ("item", "subitem")]
    rn = [b for b in ren["baris"] if b["jenis"] in ("item", "subitem")]
    n = 0
    for ip, ir in jd.cocokkan(pen, rn):
        p, q = pen[ip], rn[ir]
        if ck.norm_sat(p.get("sat") or "") != ck.norm_sat(q.get("sat") or ""):
            continue
        a = _analisa_baris(q, data, per_sheet)
        if not a:
            continue
        p.update(status="analisa", kode=a.get("kode") or q.get("kode") or "", analisa=_t(a.get("uraian")),
                 ket=f"RAB perencanaan '{ren['sheet'].strip()}' baris {q['r']} -> analisa {a.get('kode') or ''}",
                 _analisa=dict(a, _asal="RAB perencanaan"))
        n += 1
    log(f"  RAB perencanaan '{os.path.basename(path)}': {n} dari {len(pen)} item terpasang ke analisanya")
    return n


def peta_perencanaan(items, path, log=print):
    """Item Laporan Mingguan [{"nama", "satuan"}] (urut baris) -> {nama: (analisa, keterangan)} lewat RAB
    PERENCANAAN `path`: dicocokkan per baris (urutan + uraian; satuan harus sama), lalu rujukan harga satuan
    perencanaan diikuti ke sheet analisanya. None bila file bukan RAB perencanaan."""
    import ahsp_ck as ck
    import baca_rab as br
    import jadwal as jd
    try:
        ren = br.baca(path)
    except BaseException:  # noqa: BLE001
        return None
    if not ren.get("ada_sheet_analisa"):
        return None
    data, per_sheet = _blok_rab(path)
    rn = [dict(b, uraian_asli=b["uraian"], uraian=kunci_item(b)) for b in ren["baris"]
          if b["jenis"] in ("item", "subitem")]
    m = [{"uraian": x["nama"], "sat": x.get("satuan") or "", "nama": x["nama"]} for x in items]
    hasil = {}
    for im, ir in jd.cocokkan(m, rn):
        x, q = m[im], rn[ir]
        if ck.norm_sat(x["sat"]) != ck.norm_sat(q.get("sat") or ""):
            continue
        a = _analisa_baris(q, data, per_sheet)
        if a:
            hasil[x["nama"]] = (a, f"RAB perencanaan baris {q['r']} -> analisa {a.get('kode') or ''} "
                                   f"{_t(a.get('uraian'))[:60]}")
    log(f"  RAB perencanaan '{os.path.basename(path)}': {len(hasil)} dari {len(m)} item Mingguan terpasang ke "
        f"analisanya")
    return hasil


def normal(s):
    return re.sub(r"[^a-z0-9]+", " ", _t(s).lower()).strip()
