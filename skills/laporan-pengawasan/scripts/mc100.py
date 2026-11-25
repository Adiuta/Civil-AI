#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Buat MC-100: sheet 'MC 100' (template laporan fisik) dari sheet MC-0 (MC O) + realisasi Laporan Mingguan.

- Baris = baris MC O (grup / sub-grup / induk / item / sub-item / baris kosong), struktur sama.
- KONTRAK (volume, harga) & MC.O (volume, harga) disalin dari MC O; MC.100: volume = realisasi s/d minggu
  terakhir di sheet Mingguan (item dicocokkan berurutan menurut uraian), harga = harga MC.O. Jumlah = rumus.
  Tanpa addendum dan pekerjaan selesai 100 %, MC-100 = MC-0.
- REAL COST / PPN / TOTAL / PEMBULATAN ikut (PPN dari MC O). Kop & tanda tangan dibekukan; sampul MC 100.

CLI:  python mc100.py FILE.xlsx --output HASIL.xlsx [--sheet-mc0 "MC O"] [--gabung-ke FILE]
"""
import json
import os
import re
import shutil
import sys
import time

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import jadwal as jd  # noqa: E402
import laporan_lengkap as ll  # noqa: E402

SHEET = "MC 100"
AWALAN_MC0 = ("MC O", "MC-0", "MC 0", "MC0", "MC.O", "MC.0")


def _n(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def _kunci(s):
    return re.sub(r"[^a-z0-9]+", " ", str(s or "").lower()).strip()


def baca_mc0(path, sheet=None):
    """Baris blok MC O (format template laporan fisik) apa adanya + PPN."""
    wb = openpyxl.load_workbook(path, data_only=True)
    sheet = sheet or next((n for n in wb.sheetnames if n.strip().upper().startswith(AWALAN_MC0)), None)
    if not sheet:
        raise SystemExit("Sheet MC-0 (MC O) tidak ada di file itu.")
    ws = wb[sheet]
    t = ll._t
    r_kode = next((r for r in range(1, 40) if t(ws.cell(r, 2).value) == "1" and t(ws.cell(r, 4).value) == "2"), None)
    if not r_kode:
        raise SystemExit(f"Sheet '{sheet}' bukan format MC O template (baris nomor kolom 1 2 3 ... tidak ada).")
    r_rc = next(r for r in range(r_kode, ws.max_row + 1) if t(ws.cell(r, 6).value).upper().startswith("REAL COST"))
    baris = []
    for r in range(r_kode + 2, r_rc):
        b, c, d, g = (t(ws.cell(r, k).value) for k in (2, 3, 4, 7))
        b = "" if b == "0" else b
        c = "" if c == "0" else c
        vol, harga = _n(ws.cell(r, 8).value), _n(ws.cell(r, 9).value)
        if not (b or c or d) or t(ws.cell(r, 6).value).upper().startswith("JUMLAH"):
            jenis = "kosong"
        elif re.fullmatch(r"[IVXL]+", b):
            jenis = "grup"
        elif re.fullmatch(r"[IVXL]+\.\d+", b):
            jenis = "subgrup"
        elif c == "-" and d:
            jenis = "subitem"
        elif (vol is not None and (vol or harga)) or _n(ws.cell(r, 11).value) is not None:  # CCO: item baru vol MC0 '-'
            jenis = "item"
        else:
            jenis = "induk"
        baris.append({"r": r, "jenis": jenis, "no": b, "uraian": d if jenis == "subitem" else c, "sat": g or None,
                      "vol": vol, "harga": harga, "vol0": _n(ws.cell(r, 11).value), "harga0": _n(ws.cell(r, 12).value)})
    ppn = None
    for r in range(r_rc, r_rc + 4):
        m = re.search(r"PPN\s*(\d+(?:[.,]\d+)?)\s*%", t(ws.cell(r, 6).value).upper())
        if m:
            ppn = float(m.group(1).replace(",", ".")) / 100
    return {"sheet": sheet, "baris": baris, "ppn": ppn or 0.11}


def pasang_realisasi(mc, mg, log=print):
    """Isi 'vol100' tiap item MC O dari s/d minggu terakhir Mingguan (dicocokkan berurutan menurut uraian)."""
    it_mg = [b for b in mg["baris"] if b["jenis"] in ("item", "subitem")]
    j, beda = 0, []
    for b in mc["baris"]:
        if b["jenis"] not in ("item", "subitem"):
            continue
        k = _kunci(b["uraian"])
        cocok = next((i for i in range(j, min(j + 8, len(it_mg))) if _kunci(it_mg[i]["uraian"]) == k), None)
        if cocok is None:  # mis. item tanpa harga/bobot (tidak ikut dilaporkan di Mingguan): MC-100 = MC-0
            b["vol100"] = b["vol0"] if b["vol0"] is not None else b["vol"]
            beda.append(b["uraian"])
            continue
        sd = it_mg[cocok]["sd"]
        b["vol100"] = round(sd[-1], 4) if sd else 0
        if it_mg[cocok].get("r") and mg.get("minggu"):  # sel 's/d minggu ini' minggu terakhir (rumus link)
            b["sel100"] = ll.sel(mg["sheet"], mg["minggu"][-1][3] + 2, it_mg[cocok]["r"])
        j = cocok + 1
    if beda:
        log(f"  * {len(beda)} item MC-0 tidak ada di Mingguan (mis. tanpa harga/bobot) -> volume MC-100 = MC-0: "
            + "; ".join(x[:40] for x in beda[:5]) + (" ..." if len(beda) > 5 else ""))
    return beda


def buat(mc, data, path_out, template=ll.TEMPLATE, mesin=None, log=print, logo_opd=None, logo_konsultan=None,
         kop_kontraktor=None, simpan_db=False, link=False):
    """link=True (disimpan ke file yang sama): kolom kontrak & MC-0 = link ke sheet MC O (atau CCO), volume MC-100 =
    link ke s/d minggu terakhir di Mingguan; jumlah harga = volume x harga satuan."""
    import kantor
    import sampul
    baris = mc["baris"]
    data = dict(ll.DATA_KOSONG, **{k: v for k, v in (data or {}).items() if v not in (None, "")})
    P = ll.pola_template(template)
    pola = {j: r + P["mc_off"] + 1 for j, r in P["pola"].items()}   # MC 100 = MC O + 1
    wv = P["_wv"][SHEET]
    a0 = P["rab_awal"] + P["mc_off"] + 1
    r_rc = next(r for r in range(a0, wv.max_row + 1) if ll._t(wv.cell(r, 6).value).upper().startswith("REAL COST"))
    akhir = r_rc - 1
    r_ttd = next(r for r in range(r_rc, wv.max_row + 1) if "MENGETAHUI" in ll._t(wv.cell(r, 5).value).upper())
    d = len(baris) - (akhir - a0 + 1)

    os.makedirs(os.path.dirname(os.path.abspath(path_out)) or ".", exist_ok=True)
    shutil.copy(template, path_out)
    t0 = time.time()
    k = kantor.buka(path_out, mesin)
    log(f"  mengisi template dengan {k.nama} ...")

    def tahap(nm):
        log(f"  - {nm} ({time.time() - t0:.0f} dtk)")
    try:
        ll.isi_database(k, P, data)
        if link and not all(b.get("r") for b in baris):
            link = False
        sumber = ({mc["sheet"]} | {b["sel100"].split("'!")[0].strip("'").replace("''", "'")
                                   for b in baris if b.get("sel100")}) if link else set()
        for s_ in sorted(sumber):  # tempat rujukan di file sementara (mis. sheet CCO)
            if s_ not in k.sheets():
                k.tambah_sheet(s_)
        k.tambah_sheet("_pola")
        urut = ["grup", "subgrup", "induk", "item", "subitem", "kosong"]
        for i, j in enumerate(urut):
            k.salin_baris(SHEET, pola.get(j, pola["item"]), "_pola", i + 1)
        if d > 0:
            k.sisip_baris(SHEET, a0 + 2, d)
        elif d < 0:
            k.hapus_baris(SHEET, a0 + 2, -d)
        akhir2, r_rc2, r_ttd2 = akhir + d, r_rc + d, r_ttd + d
        for i, b in enumerate(baris):
            r = a0 + i
            j = b["jenis"]
            k.salin_baris("_pola", urut.index(j) + 1, SHEET, r)
            isi = [None] * 15  # B..P
            if link and j != "kosong":
                S_ = lambda c: ll.sel(mc["sheet"], c, b["r"])  # noqa: E731
                isi[0], isi[1] = ll.link(S_("B")), ll.link(S_("C"))
                isi[2] = ll.link(S_("D")) if j == "subitem" else None  # D kosong: uraian di C meluber
                if j in ("item", "subitem"):
                    isi[5], isi[6], isi[7] = ll.link(S_("G")), ll.link(S_("H")), ll.link(S_("I"))
                    isi[8] = ll.kali(f"H{r}", f"I{r}")
                    isi[9], isi[10] = ll.link(S_("K")), ll.link(S_("L"))
                    isi[11] = ll.kali(f"K{r}", f"L{r}")
                    isi[12] = ll.link(b["sel100"]) if b.get("sel100") else ll.link(f"K{r}")
                    isi[13], isi[14] = ll.link(f"L{r}"), ll.kali(f"N{r}", f"O{r}")
                k.tulis_baris(SHEET, r, 2, isi)
                continue
            if j == "subitem":
                isi[1], isi[2] = "-", b["uraian"]
            elif j != "kosong":
                isi[0] = int(b["no"]) if j == "item" and str(b["no"]).isdigit() else (b["no"] or None)
                isi[1] = b["uraian"]
            if j in ("item", "subitem"):
                isi[5] = b["sat"]
                if b["vol"] is None:  # item baru CCO: tidak ada di kontrak
                    isi[6], isi[7], isi[8] = "-", None, None
                else:
                    isi[6], isi[7], isi[8] = b["vol"], b["harga"], f"=H{r}*I{r}"
                isi[9] = b["vol0"] if b["vol0"] is not None else b["vol"]
                isi[10] = b["harga0"] if b["harga0"] is not None else b["harga"]
                isi[11] = f"=K{r}*L{r}"
                isi[12], isi[13], isi[14] = b.get("vol100"), f"=L{r}", f"=N{r}*O{r}"
            k.tulis_baris(SHEET, r, 2, isi)
        k.hapus_sheet("_pola")
        tahap(f"{len(baris)} baris ({d:+d})")
        if mc.get("cco"):
            k.tulis(SHEET, 13, 11, "CCO")
        ppn = mc["ppn"]
        k.tulis(SHEET, r_rc2 + 1, 6, f"PPN {ppn * 100:g}%")
        for col in ("J", "M", "P"):
            ci = openpyxl.utils.column_index_from_string(col)
            k.tulis(SHEET, r_rc2, ci, f"=SUM({col}{a0}:{col}{akhir2})")
            k.tulis(SHEET, r_rc2 + 1, ci, f"={ppn:g}*{col}{r_rc2}")
        # bekukan kop & tanda tangan
        sampul.bekukan(k, SHEET, 1, 1, r_ttd2 + 10, 18, lewati=set(range(a0, r_rc2 + 4)))
        k.pemisah_halaman(SHEET, [])
        k.area_cetak(SHEET, 1, 1, r_ttd2 + 8, 18)
        lebar = k.posisi_kolom(SHEET, 19) - k.posisi_kolom(SHEET, 1)
        k.skala_muat(SHEET, lebar, 0)
        tahap("kop, total & cetak")
        sampul.bangun(k, [{"jenis": "mc100"}], data, logo_opd, logo_konsultan, kop_kontraktor, log)
        for s in k.sheets():
            if s not in (SHEET, sampul.SHEET) and s != "Database" and s not in sumber:  # rujukan link
                k.hapus_sheet(s)
        k.simpan(path_out)
        tahap("disimpan")
    finally:
        k.tutup()
    return path_out


def main():
    import argparse
    ap = argparse.ArgumentParser(description="Buat MC-100 dari MC-0 + realisasi Laporan Mingguan")
    ap.add_argument("file", help="file Excel berisi sheet MC O dan Mingguan")
    ap.add_argument("--sheet-mc0", default="")
    ap.add_argument("--sheet-mingguan", default="")
    ap.add_argument("--output", required=True)
    ap.add_argument("--data", default="")
    ap.add_argument("--gabung-ke", default="")
    ap.add_argument("--mesin", default="", choices=["", "excel", "libre"])
    ap.add_argument("--kop-dinas", "--logo-opd", dest="logo_opd", default="", help="gambar kop dinas (cover)")
    ap.add_argument("--kop-pengawas", "--logo-konsultan", dest="logo_konsultan", default="",
                    help="gambar kop konsultan pengawas (cover)")
    ap.add_argument("--kop-kontraktor", default="")
    a = ap.parse_args()
    nama = openpyxl.load_workbook(a.file, read_only=True).sheetnames
    cco = next((n for n in nama if n.strip().upper().startswith("CCO")), None) if not a.sheet_mc0 else None
    mc = baca_mc0(a.file, a.sheet_mc0 or cco or None)
    mc["cco"] = bool(cco)
    add = next((n for n in nama if n.strip().upper() == "MINGGUAN ADD"), None)
    mg = jd.baca_mingguan(a.file, a.sheet_mingguan or (add if cco else None) or None)
    if cco:
        print(f"Ada addendum: baris & volume dari sheet '{cco}', realisasi dari '{mg['sheet']}'")
    beda = pasang_realisasi(mc, mg)
    it = [b for b in mc["baris"] if b["jenis"] in ("item", "subitem")]
    kurang = [b for b in it if b.get("vol100") is not None and b["vol0"] is not None and b["vol100"] < b["vol0"] - 1e-9]
    lebih = [b for b in it if b.get("vol100") is not None and b["vol0"] is not None and b["vol100"] > b["vol0"] + 1e-9]
    dasar = "CCO" if cco else "MC-0"
    print(f"{dasar} '{mc['sheet']}': {len(it)} item; realisasi dari '{mg['sheet']}' minggu terakhir "
          f"({len(mg['minggu'])} minggu): {len(it) - len(beda) - len(kurang) - len(lebih)} item = {dasar}, "
          f"{len(kurang)} kurang, {len(lebih)} lebih")
    for b in kurang[:10]:
        print(f"  * kurang: {b['uraian'][:50]} — {dasar} {b['vol0']:g}, realisasi {b['vol100']:g}")
    for b in lebih[:10]:
        print(f"  * lebih : {b['uraian'][:50]} — {dasar} {b['vol0']:g}, realisasi {b['vol100']:g}")
    data = {}
    if a.data and os.path.exists(a.data) and os.path.getsize(a.data):
        with open(a.data, encoding="utf-8") as f:
            data.update({k: v for k, v in json.load(f).items() if v not in (None, "")})
    data.update({k: v for k, v in jd.data_database(a.file).items() if v not in (None, "")})
    buat(mc, data, a.output, mesin=a.mesin or None, logo_opd=a.logo_opd or None,
         logo_konsultan=a.logo_konsultan or None, kop_kontraktor=a.kop_kontraktor or None, simpan_db=not a.gabung_ke,
         link=bool(a.gabung_ke))
    if a.gabung_ke:
        import kantor
        kantor.gabung_ke(a.gabung_ke, a.output, ["COVER", SHEET], a.mesin or None, sampul=__import__("sampul").TERAKHIR)
        os.remove(a.output)
        print(f"Selesai: {a.gabung_ke}")
    else:
        print(f"Selesai: {a.output}")


if __name__ == "__main__":
    main()
