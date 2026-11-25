#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Tahap 4 — perbarui laporan fisik LAMA (format template lama: Database, RAB, MC O, SC/TS, Mingguan, ...) ke template
baru, sebagai FILE BARU (file lama tidak diubah):

    Database + COVER + RAB + MC-0   dari sheet Database & RAB file lama (data kontrak kosong tetap kosong)
    Time Schedule (TS)              sebaran rencana tiap item tiap minggu PERSIS dari sheet SC/TS lama
                                    (diskalakan ke bobot MC-0 baru bila bobotnya sedikit berbeda)
    Laporan Mingguan                --isi draf (dibagi sesuai TS) / kosong
    Realisasi Pelaksanaan, Bulanan, Harian (aturan baru), MC-100   dibuat ulang dari Mingguan
    Addendum (CCO, SC add, Mingguan Add) belum ikut — buat lewat menu CCO.

    python perbarui_lama.py "LAPORAN LAMA.xlsx" --output "LAPORAN BARU.xlsx" [--isi draf|kosong]
           [--pemeliharaan 180] [--tanpa-harian] [--kop-dinas ... --kop-kontraktor ... --kop-pengawas ...]
"""
import datetime as dt
import difflib
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import jadwal as jd  # noqa: E402


def _t(v):
    return " ".join(str(v).split()) if v is not None else ""


def _norm(s):
    return re.sub(r"[^a-z0-9]+", " ", _t(s).lower()).strip()


# ----------------------------------------------------------------- data kontrak
def data_lama(path):
    """Data kontrak dari sheet Database lama (+ jabatan PPK baris 29-31, PPK Baru bila ada)."""
    import openpyxl
    data = jd.data_database(path)
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    nm = next((n for n in wb.sheetnames if n.strip().upper() == "DATABASE"), None)
    catatan = []
    if nm:
        baris = list(wb[nm].iter_rows(min_row=1, max_row=60, max_col=5, values_only=True))
        for i, key in zip((28, 29, 30), ("opd1", "opd2", "opd3")):
            if i < len(baris) and _t(baris[i][1]) and not data.get(key):
                data[key] = _t(baris[i][1])
        lb = {_t(b[1]).upper(): b for b in baris if len(b) > 2}
        baru = lb.get("PPK BARU")
        if baru and _t(baru[2]):
            catatan.append(f"PPK diganti PPK Baru: {_t(baru[2])} (lama: {_t(data.get('ppk'))})")
            data["ppk"] = _t(baru[2])
            nip = lb.get("NIP PPK BARU")
            data["nipppk"] = _t(nip[2]) if nip else ""
    wb.close()
    data = {k: (v.isoformat() if isinstance(v, (dt.date, dt.datetime)) else v) for k, v in data.items()}
    return data, catatan


def sheet_rab(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True)
    nama = wb.sheetnames
    wb.close()
    return next((n for n in nama if n.strip().upper() == "RAB"), None) or \
        next((n for n in nama if n.strip().upper().startswith("RAB")), None)


# ----------------------------------------------------------------- time schedule lama
def baca_sc(path, sheet=None):
    """Sebaran rencana tiap item dari sheet time schedule lama (SC / TS; bukan add / real):
    [{"no", "uraian", "bobot", "porsi": {minggu: nilai}}] urut baris. Kolom dikenali dari kepala tabel
    (NO / URAIAN / BOBOT, baris nomor minggu 1, 2, 3, ...), jadi tata letak lama yang bergeser kolom tetap terbaca."""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    if not sheet:
        calon = [n for n in wb.sheetnames if re.fullmatch(r"(SC|TS|TIME SCHEDULE|SCHEDULE|KURVA S)",
                                                          n.strip().upper())]
        sheet = calon[0] if calon else None
    if not sheet:
        raise SystemExit("Sheet time schedule lama (SC / TS) tidak ditemukan.")
    ws = wb[sheet]
    r_kep = next((r for r in range(1, 150) if _t(ws.cell(r, 2).value).upper() in ("NO", "NO.") and
                  "URAIAN" in _t(ws.cell(r, 3).value).upper()), None)
    if not r_kep:
        raise SystemExit(f"Sheet '{sheet}': kepala tabel (NO / URAIAN PEKERJAAN) tidak ditemukan.")
    k_bobot = next((c for c in range(3, 20) if _t(ws.cell(r_kep, c).value).upper().startswith("BOBOT")), None)
    r_mg, k_mg = None, []
    for r in range(r_kep, r_kep + 4):
        for c in range(4, 40):
            if ws.cell(r, c).value == 1:
                kk = [c]
                while ws.cell(r, kk[-1] + 1).value == len(kk) + 1:
                    kk.append(kk[-1] + 1)
                if len(kk) > len(k_mg):
                    r_mg, k_mg = r, kk
        if k_mg:
            break
    if not (k_bobot and k_mg):
        raise SystemExit(f"Sheet '{sheet}': kolom BOBOT / nomor minggu tidak ditemukan.")
    hasil = []
    for r in range(r_mg + 1, ws.max_row + 1):
        if any(_t(ws.cell(r, c).value).upper() == "JUMLAH" for c in range(2, 7)):
            break
        bobot = ws.cell(r, k_bobot).value
        if not isinstance(bobot, (int, float)) or bobot <= 0:
            continue
        c_, d_ = _t(ws.cell(r, 3).value), _t(ws.cell(r, 4).value)
        porsi = {i + 1: float(ws.cell(r, c).value) for i, c in enumerate(k_mg)
                 if isinstance(ws.cell(r, c).value, (int, float)) and ws.cell(r, c).value > 0}
        hasil.append({"no": _t(ws.cell(r, 2).value), "uraian": d_ if c_ in ("", "-") else c_,
                      "bobot": float(bobot), "porsi": porsi})
    wb.close()
    return sheet, hasil


def cocokkan(baru, lama):
    """Pasangan (indeks baru, indeks lama) item TS baru vs item time schedule lama, berdasar urutan & uraian."""
    a, b = [_norm(x["uraian"]) for x in baru], [_norm(x["uraian"]) for x in lama]
    if len(a) == len(b) and sum(x == y for x, y in zip(a, b)) >= 0.8 * len(a):
        return list(zip(range(len(a)), range(len(b))))
    pas = []
    for blk in difflib.SequenceMatcher(None, a, b, autojunk=False).get_matching_blocks():
        pas += [(blk.a + i, blk.b + i) for i in range(blk.size)]
    return pas


def susun_jadwal(path_baru, sc, pemeliharaan, sheet_mc0="MC O"):
    """jdw Kurva S dari MC-0 file baru (sama dengan Kurva S otomatis), sebaran per minggu dari time schedule lama."""
    import baca_rab as br
    data = jd.data_database(path_baru)
    mulai = jd.ke_tanggal(data.get("tglspk")) or jd.ke_tanggal(data.get("tglspmk"))
    waktu = int(float(data.get("waktu") or 0))
    mg = jd.minggu_kalender(mulai, waktu) if mulai and waktu else []
    if not mg:
        raise SystemExit("Tanggal SPK / waktu pelaksanaan di Database kosong: jadwal tidak bisa disusun.")
    N = len(mg)
    rab = br.baca(path_baru, sheet=sheet_mc0)
    baris = jd.susun(jd.baris_dari_rab(rab), N)
    item = [x for x in baris if x["jenis"] in ("item", "subitem") and x.get("bobot")]
    pas = cocokkan(item, sc)
    lewat = 0
    for ib, il in pas:
        porsi = {w: v for w, v in sc[il]["porsi"].items() if w <= N}
        lewat += len(sc[il]["porsi"]) - len(porsi)
        if porsi:
            x = item[ib]
            x["porsi"] = {str(w): v for w, v in porsi.items()}
            x["mulai"], x["durasi"] = min(porsi), max(porsi) - min(porsi) + 1
    tanpa = [x["uraian"] for i, x in enumerate(item) if i not in {p[0] for p in pas}]
    data = {k: (v.isoformat() if hasattr(v, "isoformat") else v) for k, v in data.items()}
    data.update(waktu=str(waktu), tglspk=mulai.isoformat())
    jdw = {"minggu": [[n, x.isoformat(), y.isoformat()] for n, x, y in mg], "baris": baris, "data": data,
           "pemeliharaan": pemeliharaan, "sumber": jd.sumber_rab(rab)}
    return jdw, {"item": len(item), "cocok": len(pas), "tanpa": tanpa, "lewat": lewat}


# ----------------------------------------------------------------- utama
def main():
    import argparse
    import laporan_berantai as lb
    ap = argparse.ArgumentParser(description="Perbarui laporan fisik lama ke template baru (file baru)")
    ap.add_argument("lama", help="file laporan fisik lama (.xlsx)")
    ap.add_argument("--output", required=True, help="file laporan baru (.xlsx)")
    ap.add_argument("--isi", default="draf", choices=["draf", "kosong"],
                    help="isian Laporan Mingguan: draf = dibagi sesuai TS, kosong")
    ap.add_argument("--pemeliharaan", type=int, default=180)
    ap.add_argument("--sheet-rab", default="")
    ap.add_argument("--sheet-ts", default="", help="sheet time schedule lama (kosong = SC / TS)")
    ap.add_argument("--tanpa-harian", action="store_true")
    ap.add_argument("--kop-dinas", default="")
    ap.add_argument("--kop-kontraktor", default="")
    ap.add_argument("--kop-pengawas", default="")
    a = ap.parse_args()
    lama, out = os.path.abspath(a.lama), os.path.abspath(a.output)
    if lama == out:
        raise SystemExit("File hasil harus berbeda dari file lama (file lama tidak diubah).")
    if os.path.exists(out):
        os.remove(out)
    print(f"Perbarui laporan lama: {os.path.basename(lama)} -> {os.path.basename(out)}")
    data, cat = data_lama(lama)
    for c in cat:
        print(f"  * {c}")
    print(f"  data kontrak: {sum(1 for v in data.values() if v not in (None, ''))} isian dari Database lama")
    s_rab = a.sheet_rab or sheet_rab(lama)
    if not s_rab:
        raise SystemExit("Sheet RAB tidak ada di file lama.")
    s_ts, sc = baca_sc(lama, a.sheet_ts or None)
    print(f"  RAB: sheet '{s_rab}'; time schedule lama: sheet '{s_ts}', {len(sc)} item")
    d_tmp = os.path.join(os.path.dirname(out), "_sementara")
    os.makedirs(d_tmp, exist_ok=True)
    p_data = os.path.join(d_tmp, "data_lama.json")
    with open(p_data, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False)
    kop = []
    for opsi, v in (("--kop-dinas", a.kop_dinas), ("--kop-kontraktor", a.kop_kontraktor),
                    ("--kop-pengawas", a.kop_pengawas)):
        if v:
            kop += [opsi, v]
    r = {"output": out, "rab": lama, "sheet": s_rab, "data": p_data, "kop": kop, "pemeliharaan": a.pemeliharaan,
         "isi_mingguan": a.isi, "langkah": ["mc0"]}
    lb.jalankan(r)
    jdw, info = susun_jadwal(out, sc, a.pemeliharaan)
    print(f"\n  jadwal: {info['cocok']}/{info['item']} item memakai sebaran time schedule lama"
          + (f"; {len(info['tanpa'])} item disusun otomatis: " + "; ".join(info["tanpa"][:5]) if info["tanpa"] else "")
          + (f"; {info['lewat']} isian minggu di luar waktu pelaksanaan diabaikan" if info["lewat"] else ""))
    p_jdw = os.path.join(d_tmp, "jadwal_lama.json")
    with open(p_jdw, "w", encoding="utf-8") as f:
        json.dump(jdw, f, ensure_ascii=False)
    langkah = ["kurva", "mingguan", "realpel", "bulanan"]
    if a.isi == "draf":
        langkah += ([] if a.tanpa_harian else ["harian"]) + ["mc100"]
    r.update(langkah=langkah, jadwal=p_jdw, harian={"minggu": "semua"})
    lb.jalankan(r)
    print(f"\nSelesai: {out}")


if __name__ == "__main__":
    main()
