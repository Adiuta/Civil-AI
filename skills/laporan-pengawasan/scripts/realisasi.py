#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Realisasi Pelaksanaan (sheet 'Real Pel' template laporan fisik): kurva S rencana vs realisasi.

    baris pekerjaan, bobot & rencana tiap minggu  = link ke sheet TS (file yang sama) / nilai (file baru)
    REALISASI kumulatif tiap minggu               = link ke Laporan Mingguan (jumlah progres s/d minggu itu);
                                                    minggu yang belum ada isian 'dalam minggu ini' = kosong
    REALISASI per minggu & DEVIASI                = rumus;  grafik: garis realisasi berhenti di minggu terakhir
    indikator rencana (minggu berjalan) / realisasi / deviasi di samping kurva (rumus, dinamis) + sampul.

    python realisasi.py "LAPORAN FISIK.xlsx" --output hasil.xlsx [--gabung-ke "LAPORAN FISIK.xlsx"]
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import jadwal as jd  # noqa: E402
import kurva_s  # noqa: E402

SHEET = "Real Pel"


def susun(path, sheet_ts=None, sheet_mg=None, pemeliharaan=180):
    """jdw untuk kurva_s.buat dari sheet TS & Mingguan di file `path`."""
    ts = jd.baca_ts(path, sheet_ts or None)
    mg = jd.baca_mingguan(path, sheet_mg or None)
    item_mg = [b for b in mg["baris"] if b["jenis"] in ("item", "subitem")]
    r1 = min((b["r"] for b in item_mg), default=None)
    r2 = max((b["r"] for b in item_mg), default=None)
    blok, nilai = {}, {}
    for i, (n, _, _, c) in enumerate(mg["minggu"]):
        if mg.get("r_ren"):
            blok[n] = {"dalam": c + 1, "kum": (mg["r_ren"] + 1, c + 4)}  # baris REALISASI, kolom % thd bobot
        ada = any((b.get("dalam") or [0] * (i + 1))[i] for b in item_mg)
        if ada:
            nilai[n] = sum((b["sd"][i] / b["vol"] * b["bobot"]) for b in item_mg
                           if b.get("vol") and b.get("bobot") and i < len(b.get("sd") or []))
    data = {k: (v.isoformat() if hasattr(v, "isoformat") else v) for k, v in jd.data_database(path).items()}
    return {"minggu": [[n, a.isoformat() if a else None, b.isoformat() if b else None] for n, a, b in ts["minggu"]],
            "baris": ts["baris"], "data": data, "pemeliharaan": pemeliharaan,
            "tpl": SHEET, "nama_sheet": SHEET, "cermin": ts["sheet"], "kol_mg": ts.get("kol_mg") or [],
            "realisasi": {"sheet": mg["sheet"], "r1": r1, "r2": r2, "blok": blok, "nilai": nilai},
            "jenis_sampul": "realpel", "judul_sampul": "REALISASI PELAKSANAAN"}


def main():
    import argparse
    ap = argparse.ArgumentParser(description="Realisasi Pelaksanaan (kurva S rencana vs realisasi) dari TS & Mingguan")
    ap.add_argument("file", help="file Excel berisi sheet TS dan Mingguan")
    ap.add_argument("--sheet-ts", default="")
    ap.add_argument("--sheet-mingguan", default="")
    ap.add_argument("--pemeliharaan", type=int, default=180)
    ap.add_argument("--output", required=True)
    ap.add_argument("--gabung-ke", default="")
    ap.add_argument("--mesin", default="", choices=["", "excel", "libre"])
    ap.add_argument("--kop-dinas", "--logo-opd", dest="logo_opd", default="", help="gambar kop dinas (cover)")
    ap.add_argument("--kop-pengawas", "--logo-konsultan", dest="logo_konsultan", default="",
                    help="gambar kop konsultan pengawas (cover)")
    ap.add_argument("--kop-kontraktor", default="")
    a = ap.parse_args()
    jdw = susun(a.file, a.sheet_ts, a.sheet_mingguan, a.pemeliharaan)
    n_real = len(jdw["realisasi"]["nilai"])
    print(f"TS '{jdw['cermin']}': {len(jdw['minggu'])} minggu; Mingguan '{jdw['realisasi']['sheet']}': "
          f"{n_real} minggu sudah ada isian realisasi")
    kurva_s.buat(jdw, a.output, mesin=a.mesin or None, logo_opd=a.logo_opd or None,
                 logo_konsultan=a.logo_konsultan or None, kop_kontraktor=a.kop_kontraktor or None,
                 link=bool(a.gabung_ke))
    if a.gabung_ke:
        import kantor
        import sampul
        kantor.gabung_ke(a.gabung_ke, a.output, ["COVER", SHEET], a.mesin or None, sampul=sampul.TERAKHIR)
        os.remove(a.output)
        print(f"Selesai: {a.gabung_ke}")
    else:
        print(f"Selesai: {a.output}")


if __name__ == "__main__":
    main()
