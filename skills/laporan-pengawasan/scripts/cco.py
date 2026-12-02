#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
CCO / Addendum: sheet 'CCO' (layout MC O, seperti laporan Menanga): MC0 | CCO | pekerjaan tambah | kurang.

Baris = struktur MC-0; volume & harga CCO dari:
  - RAB addendum (file Excel, sheet & kelompok harga dipilih): item dicocokkan ke MC-0 berurutan menurut uraian
    (+ satuan). Item addendum yang tidak ada di MC-0 = ITEM BARU, disisipkan di grupnya sesuai urutan RAB
    addendum (volume MC0 '-', ditandai kuning). Item MC-0 yang tidak ada di addendum: volume CCO 0 (kurang).
  - isian manual di app (JSON baris), atau gabungan keduanya (addendum dulu, lalu dikoreksi di app).
Bobot (kolom U/V) dihitung dari jumlah CCO. Tanggal mulai berlaku & nomor addendum disimpan di sel penanda
(kolom Z baris 1, di luar area cetak) untuk dipakai TS Add / Mingguan Add / Bulanan Add.

CLI:
  python cco.py FILE_MC0.xlsx --output HASIL.xlsx --mulai 2026-07-17 [--ke I]
         [--addendum RAB_ADD.xlsx --sheet-add NAMA --kelompok N] [--baris baris.json] [--gabung-ke FILE]
         [--reschedule [--pemeliharaan 180]]   (+ time schedule RE - SCHEDULE / sheet 'TS Add')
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
import mc100  # noqa: E402

SHEET = "CCO"
TPL = "MC O"
PENANDA = (1, 26)   # Z1


def _kunci(s):
    return re.sub(r"[^a-z0-9]+", " ", str(s or "").lower()).strip()


def _sat(s):
    return re.sub(r"[^a-z0-9]", "", str(s or "").lower()).replace("m1", "m").replace("ml", "m")


def baris_awal(mc):
    """Baris CCO awal = MC-0 (volume & harga CCO = MC-0)."""
    hasil = []
    for b in mc["baris"]:
        x = {"jenis": b["jenis"], "no": b["no"], "uraian": b["uraian"], "sat": b["sat"], "baru": False,
             "r": b.get("r")}  # baris MC-0: format baris CCO (tebal, sembunyi) ikut MC-0
        if b["jenis"] in ("item", "subitem"):
            v0 = b["vol0"] if b["vol0"] is not None else b["vol"]
            h0 = b["harga0"] if b["harga0"] is not None else b["harga"]
            x.update(vol0=v0, harga0=h0, vol1=v0, harga1=h0)
        hasil.append(x)
    return hasil


def gabung_addendum(rows, add, log=print):
    """Isi volume/harga CCO dari RAB addendum (hasil baca_rab.baca); sisipkan item baru. Mengubah `rows`."""
    item_mc = [i for i, r in enumerate(rows) if r["jenis"] in ("item", "subitem")]
    for i in item_mc:
        rows[i]["vol1"] = 0.0  # tidak ada di addendum = dikurangi seluruhnya
        rows[i]["ada"] = False
    ptr, sisip, n_cocok, header = 0, {}, 0, None
    for b in add["baris"]:
        if b["jenis"] in ("grup", "subgrup", "induk"):
            header = b
            continue
        if b["jenis"] not in ("item", "subitem"):
            continue
        k, s = _kunci(b["uraian"]), _sat(b.get("sat"))
        cocok = None
        for j in list(range(ptr, min(ptr + 25, len(item_mc)))) + list(range(0, ptr)):
            r = rows[item_mc[j]]
            if not r.get("ada") and _kunci(r["uraian"]) == k and (not s or not _sat(r["sat"]) or _sat(r["sat"]) == s):
                cocok = j
                break
        if cocok is not None:
            r = rows[item_mc[cocok]]
            r["vol1"] = b.get("vol") or 0
            r["harga1"] = b.get("harga") if b.get("harga") is not None else r["harga0"]
            r["ada"] = True
            ptr = cocok + 1
            n_cocok += 1
            continue
        # item baru: sisipkan setelah item MC-0 terakhir yang cocok (di grupnya)
        pos = item_mc[ptr - 1] if ptr else (item_mc[0] - 1 if item_mc else len(rows) - 1)
        daftar = sisip.setdefault(pos, [])
        if header is not None and header.get("_dipakai") is not True and \
                not any(_kunci(r["uraian"]) == _kunci(header["uraian"]) for r in rows if r["jenis"] == header["jenis"]):
            daftar.append({"jenis": "induk" if header["jenis"] == "induk" else header["jenis"], "no": header.get("no"),
                           "uraian": header["uraian"], "sat": None, "baru": True})
            header["_dipakai"] = True
        daftar.append({"jenis": b["jenis"], "no": "" if b["jenis"] == "subitem" else (b.get("no") or ""),
                       "uraian": b["uraian"],
                       "sat": b.get("sat"), "vol0": None, "harga0": None, "vol1": b.get("vol") or 0,
                       "harga1": b.get("harga") or 0, "baru": True})
    for pos in sorted(sisip, reverse=True):
        rows[pos + 1:pos + 1] = sisip[pos]
    n_baru = sum(len(v) for v in sisip.values())
    n_hilang = sum(1 for i in item_mc if not rows[i if i < len(rows) else 0].get("ada", True))
    log(f"  addendum: {n_cocok} item cocok dengan MC-0, {n_baru} baris baru, "
        f"{sum(1 for r in rows if r.get('ada') is False)} item MC-0 tidak ada di addendum (CCO = 0)")
    _nomori(rows)
    return rows


def _nomori(rows):
    """Nomor TIDAK dibuat ulang: item MC-0 memakai nomor MC-0, item baru memakai nomor dari RAB addendum
    (apa adanya). Hanya sub-item diberi tanda '-' (format kolom uraian template)."""
    for r in rows:
        if r["jenis"] == "subitem":
            r["no"] = "-"


def terapkan_simpan(rows, simpan):
    """Isian CCO tersimpan di data proyek (format baris CCO tanpa 'r') -> rows (= baris_awal MC-0 file hasil
    bangun): volume/harga CCO item MC-0 dicocokkan berurutan (uraian bila jumlah item beda), item/induk baru
    disisipkan sesudah item MC-0 yang sama seperti di data. Mengubah `rows`."""
    def is_item(x):
        return x["jenis"] in ("item", "subitem")
    it_rows = [i for i, r in enumerate(rows) if is_item(r)]
    lama = [x for x in simpan if is_item(x) and not x.get("baru")]
    pas = (list(zip(range(len(it_rows)), range(len(lama)))) if len(it_rows) == len(lama)
           else jd.cocokkan([rows[i] for i in it_rows], lama))
    for a, b in pas:
        r, x = rows[it_rows[a]], lama[b]
        r["vol1"] = x.get("vol1") if x.get("vol1") is not None else 0.0
        r["harga1"] = x.get("harga1") if x.get("harga1") is not None else r.get("harga0")
    sisip, k = {}, 0
    for x in simpan:
        if x.get("baru"):
            y = {kk: x.get(kk) for kk in ("jenis", "no", "uraian", "sat", "vol1", "harga1")}
            y.update(baru=True, vol0=None, harga0=None)
            sisip.setdefault(k, []).append(y)
        elif is_item(x):
            k += 1
    for k in sorted(sisip, reverse=True):
        if not it_rows:
            pos = len(rows)
        elif k > 0:
            pos = it_rows[min(k, len(it_rows)) - 1] + 1
        else:
            pos = it_rows[0]
        rows[pos:pos] = sisip[k]
    _nomori(rows)
    return rows


def ringkas(rows):
    it = [r for r in rows if r["jenis"] in ("item", "subitem")]
    j0 = sum((r.get("vol0") or 0) * (r.get("harga0") or 0) for r in it)
    j1 = sum((r.get("vol1") or 0) * (r.get("harga1") or 0) for r in it)
    tambah = sum(max(0, (r.get("vol1") or 0) - (r.get("vol0") or 0)) * (r.get("harga1") or 0) for r in it)
    kurang = sum(max(0, (r.get("vol0") or 0) - (r.get("vol1") or 0)) * (r.get("harga1") or 0) for r in it)
    return {"item": len(it), "baru": sum(1 for r in it if r.get("baru")), "mc0": j0, "cco": j1,
            "tambah": tambah, "kurang": kurang}


def buat(rows, data, path_out, mulai, ke="I", ppn=0.11, template=ll.TEMPLATE, mesin=None, log=print,
         logo_opd=None, logo_konsultan=None, kop_kontraktor=None, simpan_db=False, sumber=None):
    """sumber = (file, sheet MC-0): format baris CCO (tebal / miring / garis, rata, sembunyi) ikut MC-0."""
    import kantor
    import sampul
    data = dict(ll.DATA_KOSONG, **{k: v for k, v in (data or {}).items() if v not in (None, "")})
    P = ll.pola_template(template)
    off = P["mc_off"]
    pola = {j: r + off for j, r in P["pola"].items()}
    wv = P["_wv"][TPL]
    a0 = P["rab_awal"] + off
    r_rc = next(r for r in range(a0, wv.max_row + 1) if ll._t(wv.cell(r, 6).value).upper().startswith("REAL COST"))
    akhir = r_rc - 1
    r_ttd = next(r for r in range(r_rc, wv.max_row + 1) if ll._t(wv.cell(r, 5).value).upper().startswith("MENGETAHUI"))
    d = len(rows) - (akhir - a0 + 1)
    from openpyxl.utils import get_column_letter as L

    os.makedirs(os.path.dirname(os.path.abspath(path_out)) or ".", exist_ok=True)
    shutil.copy(template, path_out)
    t0 = time.time()
    k = kantor.buka(path_out, mesin)
    log(f"  mengisi template dengan {k.nama} ...")

    def tahap(nm):
        log(f"  - {nm} ({time.time() - t0:.0f} dtk)")
    try:
        ll.isi_database(k, P, data)
        k.tambah_sheet("_pola")
        urut = ["grup", "subgrup", "induk", "item", "subitem", "kosong"]
        for i, j in enumerate(urut):
            k.salin_baris(TPL, pola.get(j, pola["item"]), "_pola", i + 1)
        if d > 0:
            k.sisip_baris(TPL, a0 + 2, d)
        elif d < 0:
            k.hapus_baris(TPL, a0 + 2, -d)
        akhir2, r_rc2, r_ttd2 = akhir + d, r_rc + d, r_ttd + d
        for i, b in enumerate(rows):
            r = a0 + i
            j = b["jenis"] if b["jenis"] in urut else "kosong"
            k.salin_baris("_pola", urut.index(j) + 1, TPL, r)
            isi = [None] * 22  # B..W
            if j == "subitem":
                isi[1], isi[2] = "-", b["uraian"]
            elif j != "kosong":
                isi[0] = int(b["no"]) if j == "item" and str(b.get("no") or "").isdigit() else (b.get("no") or None)
                isi[1] = b["uraian"]
            if j in ("item", "subitem"):
                isi[5] = b.get("sat")
                if b.get("vol0") is None:
                    isi[6], isi[7], isi[8] = "-", None, None
                else:
                    isi[6], isi[7], isi[8] = b["vol0"], b["harga0"], f"=H{r}*I{r}"
                isi[9], isi[10], isi[11] = b.get("vol1") or 0, b.get("harga1") or 0, f"=K{r}*L{r}"
                h = f"N(H{r})"
                isi[12] = f"=IF(K{r}>{h},K{r}-{h},0)"
                isi[13] = f"=N{r}*L{r}"
                isi[14] = f"=IF({h}>K{r},{h}-K{r},0)"
                isi[15] = f"=P{r}*L{r}"
                isi[16] = "baru" if b.get("baru") else None
                isi[19] = f"=+M{r}/$M${r_rc2}*100"
                isi[20] = f"=+ROUND(U{r},3)"
                isi[21] = f"=+V{r}-U{r}"
            k.tulis_baris(TPL, r, 2, isi)
            if b.get("baru"):
                k.warnai(TPL, r, 2, 18, "FFF2CC")
        k.hapus_sheet("_pola")
        tahap(f"{len(rows)} baris CCO ({d:+d})")
        if sumber and sumber[0]:
            pas = [(a0 + i, b["r"]) for i, b in enumerate(rows) if b.get("r")]
            celah = [a0 + i for i, b in enumerate(rows) if not b.get("r")]
            n_f = kantor.ikut_format(k, TPL, sumber[0], sumber[1], pas, [(c, c) for c in range(2, 24)], log,
                                     celah=celah)
            tahap(f"format {n_f} baris mengikuti '{sumber[1]}'")
        # judul, kepala kolom, total, PPN
        k.tulis(TPL, 2, 2, "CONTRACT CHANGE ORDER ( CCO )" + (f" - ADDENDUM {ke}" if ke else ""))
        k.tulis(TPL, 13, 8, "MC0")
        k.tulis(TPL, 13, 11, "CCO")
        for col in ("J", "M", "O", "Q", "U", "V"):
            ci = openpyxl.utils.column_index_from_string(col)
            k.tulis(TPL, r_rc2, ci, f"=SUM({col}{a0}:{col}{akhir2})")
        k.tulis(TPL, r_rc2 + 1, 6, f"PPN {ppn * 100:g}%")
        for col in ("J", "M", "O", "Q"):
            ci = openpyxl.utils.column_index_from_string(col)
            k.tulis(TPL, r_rc2 + 1, ci, f"={ppn:g}*{col}{r_rc2}")
        k.tulis(TPL, PENANDA[0], PENANDA[1], f"cco:mulai={mulai};ke={ke}")
        sampul.bekukan(k, TPL, 1, 1, r_ttd2 + 10, 19, lewati=set(range(a0, r_rc2 + 4)))
        k.pemisah_halaman(TPL, [])
        k.area_cetak(TPL, 1, 1, r_ttd2 + 8, 19)
        k.skala_muat(TPL, k.posisi_kolom(TPL, 20) - k.posisi_kolom(TPL, 1), 0)
        k.ganti_nama_sheet(TPL, SHEET)
        tahap("judul, total & cetak")
        sampul.bangun(k, [{"jenis": "addendum", "no": ke}], data, logo_opd, logo_konsultan, kop_kontraktor, log)
        for s in k.sheets():
            if s not in (SHEET, sampul.SHEET) and s != "Database":  # Database ikut: rumus link merujuknya
                k.hapus_sheet(s)
        k.simpan(path_out)
        tahap("disimpan")
    finally:
        k.tutup()
    return path_out


def baca_penanda(path):
    """{'mulai': date, 'ke': 'I', 'sheet': 'CCO'} dari sheet CCO di file, atau None."""
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception:  # noqa: BLE001
        return None
    nama = next((n for n in wb.sheetnames if n.strip().upper().startswith("CCO")), None)
    if not nama:
        return None
    ws = wb[nama]
    v = None
    for row in ws.iter_rows(min_row=1, max_row=1, min_col=PENANDA[1], max_col=PENANDA[1], values_only=True):
        v = row[0]
    hasil = {"sheet": nama, "mulai": None, "ke": "I"}
    for bag in str(v or "").replace("cco:", "").split(";"):
        if "=" in bag:
            a, b = bag.split("=", 1)
            hasil[a.strip()] = jd.ke_tanggal(b.strip()) if a.strip() == "mulai" else b.strip()
    return hasil


def main():
    import argparse
    import baca_rab as br
    ap = argparse.ArgumentParser(description="Buat CCO / Addendum (layout MC O) dari MC-0 + RAB addendum / isian app")
    ap.add_argument("file", help="file Excel berisi sheet MC O")
    ap.add_argument("--output", required=True)
    ap.add_argument("--mulai", required=True, help="tanggal addendum mulai berlaku (yyyy-mm-dd / dd/mm/yyyy)")
    ap.add_argument("--ke", default="I", help="addendum ke- (I, II, ...)")
    ap.add_argument("--addendum", default="", help="file RAB addendum")
    ap.add_argument("--sheet-add", default="")
    ap.add_argument("--kelompok", type=int, default=0)
    ap.add_argument("--baris", default="", help="JSON baris CCO dari app (menggantikan --addendum)")
    ap.add_argument("--cco-data", default="", help="JSON isian CCO tersimpan di data proyek (data_fisik)")
    ap.add_argument("--data", default="")
    ap.add_argument("--gabung-ke", default="")
    ap.add_argument("--mesin", default="", choices=["", "excel", "libre"])
    ap.add_argument("--kop-dinas", "--logo-opd", dest="logo_opd", default="", help="gambar kop dinas (cover)")
    ap.add_argument("--kop-pengawas", "--logo-konsultan", dest="logo_konsultan", default="",
                    help="gambar kop konsultan pengawas (cover)")
    ap.add_argument("--kop-kontraktor", default="")
    ap.add_argument("--reschedule", action="store_true",
                    help="sesudah CCO: buat juga time schedule RE - SCHEDULE (sheet 'TS Add') dari sheet CCO")
    ap.add_argument("--pemeliharaan", type=int, default=180, help="--reschedule: masa pemeliharaan (hari)")
    a = ap.parse_args()
    mulai = jd.ke_tanggal(a.mulai)
    if not mulai:
        raise SystemExit(f"Tanggal addendum tidak dikenali: {a.mulai}")
    mc = mc100.baca_mc0(a.file)
    if a.cco_data:
        with open(a.cco_data, encoding="utf-8") as f:
            rows = terapkan_simpan(baris_awal(mc), json.load(f))
    elif a.baris:
        with open(a.baris, encoding="utf-8") as f:
            rows = json.load(f)
    else:
        rows = baris_awal(mc)
        if a.addendum:
            add = br.baca(a.addendum, sheet=a.sheet_add or None, kelompok=a.kelompok - 1 if a.kelompok else None,
                          ikut_sembunyi=True)
            gabung_addendum(rows, add)
    rk = ringkas(rows)
    print(f"CCO addendum {a.ke} mulai {mulai:%d/%m/%Y}: {rk['item']} item ({rk['baru']} baru); MC0 Rp {rk['mc0']:,.0f}"
          f" -> CCO Rp {rk['cco']:,.0f} (tambah Rp {rk['tambah']:,.0f}, kurang Rp {rk['kurang']:,.0f})")
    data = {}
    if a.data and os.path.exists(a.data) and os.path.getsize(a.data):
        with open(a.data, encoding="utf-8") as f:
            data.update({k: v for k, v in json.load(f).items() if v not in (None, "")})
    data.update({k: v for k, v in jd.data_database(a.file).items() if v not in (None, "")})
    buat(rows, data, a.output, mulai.isoformat(), a.ke, mc["ppn"], mesin=a.mesin or None, logo_opd=a.logo_opd or None,
         logo_konsultan=a.logo_konsultan or None, kop_kontraktor=a.kop_kontraktor or None, simpan_db=not a.gabung_ke,
         sumber=(a.file, mc["sheet"]))
    if a.gabung_ke:
        import kantor
        kantor.gabung_ke(a.gabung_ke, a.output, ["COVER", SHEET], a.mesin or None, sampul=__import__("sampul").TERAKHIR)
        os.remove(a.output)
    hasil = a.gabung_ke or a.output
    if a.reschedule:
        reschedule(hasil, a)
    print(f"Selesai: {hasil}")


def reschedule(path, a):
    """Time schedule RE - SCHEDULE (sheet 'TS Add') dari sheet CCO, ditambahkan ke file `path`."""
    import kurva_s
    print("\nRe-schedule (TS Add) dari sheet CCO ...")
    tmp = os.path.join(os.path.dirname(os.path.abspath(path)), "_sementara")
    os.makedirs(tmp, exist_ok=True)
    args = ["--mc0", path, "--sheet", SHEET, "--nama-sheet", "TS Add", "--judul", "RE - SCHEDULE",
            "--pemeliharaan", str(a.pemeliharaan), "--output", os.path.join(tmp, "ts_add.xlsx"), "--gabung-ke", path]
    for opsi, v in (("--kop-dinas", a.logo_opd), ("--kop-pengawas", a.logo_konsultan),
                    ("--kop-kontraktor", a.kop_kontraktor)):
        if v:
            args += [opsi, v]
    lama = sys.argv
    sys.argv = ["kurva_s.py"] + args
    try:
        kurva_s.main()
    finally:
        sys.argv = lama


if __name__ == "__main__":
    main()
