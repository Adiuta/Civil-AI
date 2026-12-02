#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Laporan fisik LENGKAP sekali jalan: langkah yang dipilih dijalankan berurutan ke SATU file:

    MC-0 -> Kurva S -> Laporan Mingguan -> [CCO -> TS Add -> Mingguan Add] -> Realisasi Pelaksanaan -> Bulanan
    -> Harian -> MC-100

Tiap langkah memanggil script menunya sendiri (sama seperti tombol di halaman Laporan Fisik), hasilnya digabung
ke file yang sama (link antar-sheet & ke Database tetap hidup). Bila satu langkah gagal, proses berhenti.

    python laporan_berantai.py --rencana rencana.json

rencana.json:
    {"output": "...xlsx", "rab": "...", "sheet": "RAB", "kelompok": 0, "analisa": "", "data": "data.json",
     "kop": ["--kop-dinas", "...", ...], "tanpa_kuning": false, "jadwal": "(opsional) JSON jadwal Kurva S",
     "langkah": ["mc0", "kurva", "mingguan", "cco", "bulanan", "harian", "mc100"],
     "pemeliharaan": 180, "isi_mingguan": "draf",
     "cco": {"addendum": "...", "sheet_add": "", "mulai": "2026-12-01", "ke": "I"},
     "harian": {"minggu": "terakhir", "libur": "", "ahsp": "", "pdf": false}}
Bangun ulang dari data proyek (data_fisik.py): "rab_json" (pengganti "rab"), "porsi" (jadwal item tersimpan) dan
"volume" (volume 'dalam minggu ini' tersimpan -> --isi data).
"""
import importlib
import json
import os
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

URUTAN = ("mc0", "kurva", "mingguan", "cco", "realpel", "bulanan", "harian", "mc100")
NAMA = {"mc0": "MC-0", "kurva": "Kurva S", "mingguan": "Laporan Mingguan", "cco": "CCO / Addendum",
        "bulanan": "Laporan Bulanan", "harian": "Laporan Harian", "mc100": "MC-100",
        "realpel": "Realisasi Pelaksanaan",
        "ts_add": "Re-schedule (TS Add)", "mingguan_add": "Laporan Mingguan Add"}


def _jalankan(modul, args):
    """Jalankan main() script menu di proses ini (sama dengan tombol menu). SystemExit != 0 -> galat."""
    lama = sys.argv
    sys.argv = [modul + ".py"] + [str(a) for a in args]
    try:
        importlib.import_module(modul).main()
    except SystemExit as e:
        if e.code not in (None, 0):
            raise RuntimeError(e.code if isinstance(e.code, str) else f"berhenti dengan kode {e.code}")
    finally:
        sys.argv = lama


def _sementara(output, nama):
    d = os.path.join(os.path.dirname(os.path.abspath(output)), "_sementara")
    os.makedirs(d, exist_ok=True)
    return os.path.join(d, f"{nama}.xlsx")


def rencana_langkah(r):
    """[(kunci, modul, args)] sesuai pilihan; CCO menambah TS Add & Mingguan Add."""
    out, kop = r["output"], list(r.get("kop") or [])
    pilih = [x for x in URUTAN if x in set(r.get("langkah") or [])]
    hasil = []
    for x in pilih:
        if x == "mc0":
            sumber = ["--rab-json", r["rab_json"]] if r.get("rab_json") else ["--rab", r["rab"]]
            a = sumber + ["--output", out, "--data", r.get("data", ""),
                 "--bagian", "database,cover,rab,mc0", "--sheet", r.get("sheet", "")] + kop
            if r.get("kelompok"):
                a += ["--kelompok", r["kelompok"]]
            if r.get("analisa"):
                a += ["--analisa", r["analisa"]]
            if r.get("ubah"):
                a += ["--ubah", r["ubah"]]
            if r.get("tanpa_kuning"):
                a.append("--tanpa-kuning")
            hasil.append((x, "laporan_lengkap", a))
        elif x == "kurva":
            sumber = ["--jadwal", r["jadwal"]] if r.get("jadwal") else ["--mc0", out, "--sheet", r.get("sheet_mc0", "MC O")]
            if r.get("porsi"):
                sumber += ["--porsi", r["porsi"]]
            hasil.append((x, "kurva_s", sumber + ["--pemeliharaan", r.get("pemeliharaan", 180),
                                                  "--output", _sementara(out, "ts"), "--gabung-ke", out] + kop))
        elif x == "mingguan":
            isi = (["--isi", "data", "--volume", r["volume"]] if r.get("volume")
                   else ["--isi", r.get("isi_mingguan", "draf")])
            hasil.append((x, "mingguan", [out] + isi + ["--minggu", r.get("minggu_mingguan") or "semua",
                                                        "--output", _sementara(out, "mingguan"),
                                                        "--gabung-ke", out] + kop))
        elif x == "cco":
            c = r.get("cco") or {}
            sumber = (["--cco-data", c["cco_data"]] if c.get("cco_data")
                      else ["--addendum", c.get("addendum", "")])
            a = [out, "--mulai", c.get("mulai", ""), "--ke", c.get("ke") or "I"] + sumber + [
                "--output", _sementara(out, "cco"), "--gabung-ke", out] + kop
            if c.get("sheet_add"):
                a += ["--sheet-add", c["sheet_add"]]
            hasil.append((x, "cco", a))
            # re-schedule addendum (TS Add, judul RE - SCHEDULE) dari sheet CCO selalu ikut
            hasil.append(("ts_add", "kurva_s", ["--mc0", out, "--sheet", "CCO", "--nama-sheet", "TS Add",
                                                "--judul", "RE - SCHEDULE", "--pemeliharaan",
                                                r.get("pemeliharaan", 180),
                                                "--output", _sementara(out, "ts_add"), "--gabung-ke", out] + kop))
            if "mingguan" in pilih:
                isi = (["--isi", "data", "--volume", r["volume"]] if r.get("volume")
                       else ["--isi", r.get("isi_mingguan", "draf")])
                hasil.append(("mingguan_add", "mingguan",
                              [out, "--add"] + isi + [
                               "--output", _sementara(out, "mingguan_add"), "--gabung-ke", out] + kop))
        elif x == "realpel":
            hasil.append((x, "realisasi", [out, "--pemeliharaan", r.get("pemeliharaan", 180),
                                           "--output", _sementara(out, "realpel"), "--gabung-ke", out] + kop))
        elif x == "bulanan":
            hasil.append((x, "bulanan", [out, "--bulan", r.get("bulan_bulanan") or "semua",
                                         "--output", _sementara(out, "bulanan"), "--gabung-ke", out] + kop))
        elif x == "harian":
            h = r.get("harian") or {}
            a = [out, "--generate", "harian", "--minggu", h.get("minggu") or "terakhir",
                 "--output", os.path.dirname(os.path.abspath(out)), "--gabung-ke"]
            if h.get("libur"):
                a += ["--libur", h["libur"]]
            if h.get("ahsp"):
                a += ["--ahsp", h["ahsp"]]
            if h.get("data"):
                a += ["--harian-data", h["data"]]
            if not h.get("pdf"):
                a.append("--tanpa-pdf")
            hasil.append((x, "laporan_fisik", a))
        elif x == "mc100":
            hasil.append((x, "mc100", [out, "--output", _sementara(out, "mc100"), "--gabung-ke", out] + kop))
    return hasil


def jalankan(r):
    """Jalankan langkah rencana `r` berurutan; galat -> SystemExit dengan langkah yang gagal."""
    langkah = rencana_langkah(r)
    if not langkah:
        raise SystemExit("Tidak ada laporan yang dipilih.")
    if "mc0" not in r.get("langkah", []) and not os.path.exists(r["output"]):
        raise SystemExit(f"File laporan tidak ada: {r['output']}")
    import kantor
    kantor.cek_folder_tulis(r["output"])
    print(f"Laporan lengkap: {len(langkah)} langkah -> {r['output']}")
    print("  " + " -> ".join(NAMA[k] for k, _, _ in langkah))
    t0 = time.time()
    for i, (kunci, modul, args) in enumerate(langkah, 1):
        print(f"\n[{i}/{len(langkah)}] {NAMA[kunci]} ...")
        t1 = time.time()
        try:
            _jalankan(modul, args)
        except Exception as e:  # noqa: BLE001
            lanjut = (f"\nLangkah sebelumnya sudah tersimpan di {r['output']}; perbaiki lalu lanjutkan dari menu "
                      f"{NAMA[kunci]}." if i > 1 or "mc0" not in r.get("langkah", []) else "")
            raise SystemExit(f"\nGagal di langkah {i} ({NAMA[kunci]}): {e}{lanjut}")
        print(f"[{i}/{len(langkah)}] {NAMA[kunci]} selesai ({time.time() - t1:.0f} dtk)")
    print(f"\nSelesai semua ({time.time() - t0:.0f} dtk): {r['output']}")


def main():
    import argparse
    ap = argparse.ArgumentParser(description="Laporan fisik lengkap sekali jalan (MC-0 s/d MC-100)")
    ap.add_argument("--rencana", required=True, help="JSON rencana (lihat docstring)")
    a = ap.parse_args()
    with open(a.rencana, encoding="utf-8") as f:
        jalankan(json.load(f))


if __name__ == "__main__":
    main()
