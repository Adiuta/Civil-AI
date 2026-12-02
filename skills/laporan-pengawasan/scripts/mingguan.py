#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Buat Laporan Mingguan: sheet 'Mingguan' (template laporan fisik) dari sheet TS (Kurva S) + sampul tiap minggu.

- Baris item = baris TS (grup / sub-grup / induk / item / sub-item): uraian, volume, satuan, bobot.
- Satu blok 5 kolom per minggu (s/d minggu lalu | dalam minggu ini | s/d minggu ini | % s/d minggu ini |
  % thd bobot); jumlah blok = jumlah minggu TS (blok disisip/dihapus di dalam template). Tiap minggu dicetak
  1 halaman (kolom A:J diulang).
- 'Dalam minggu ini' (volume) bisa:  draf  = dari rencana kurva S (volume x bobot rencana minggu itu / bobot item,
  dibulatkan, sisa ke minggu terakhir), atau  kosong  = diisi sendiri (form app / Excel). Kolom lain rumus.
- RENCANA = kumulatif rencana TS, REALISASI = jumlah % thd bobot, DEVIASI = selisihnya.
- Kop & tanda tangan dibekukan jadi nilai; sheet COVER berisi sampul tiap minggu.

CLI:  python mingguan.py FILE_DENGAN_TS.xlsx --output HASIL.xlsx [--isi draf|kosong] [--gabung-ke FILE]
"""
import json
import os
import shutil
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import jadwal as jd  # noqa: E402
import buat_laporan as bl  # noqa: E402
import laporan_lengkap as ll  # noqa: E402

SHEET = "Mingguan"
K0 = 11          # K: kolom pertama blok minggu I
LEBAR = 5        # kolom per minggu
N_TEMPLATE = 9   # template: minggu I..IX (K..BC)
ROMAWI = jd.ROMAWI


def volume_draf(b, n_minggu):
    """Volume 'dalam minggu ini' per minggu dari rencana kurva S (bobot rencana minggu / bobot item x volume)."""
    vol, bobot, mg = b.get("vol") or 0, b.get("bobot") or 0, b.get("mg") or []
    hasil = [None] * n_minggu
    target = vol - (b.get("awal") or 0)   # addendum: sisa volume sesudah progres sebelum addendum
    if not vol or not bobot or target <= 1e-9:
        return hasil
    idx = [i for i, v in enumerate(mg[:n_minggu]) if v]
    if not idx:  # rencana sisa minggu kosong (mis. pekerjaan dijadwalkan sebelum addendum): taruh di minggu pertama
        hasil[0] = round(target, 3)
        return hasil
    tot = sum(mg[i] for i in idx)
    sisa = target
    for j, i in enumerate(idx):
        v = round(target * mg[i] / tot, 3) if j < len(idx) - 1 else round(sisa, 3)
        hasil[i] = v
        sisa -= v
    return hasil


def _pola_mingguan(P):
    """Baris pola sheet Mingguan per jenis (Mingguan mencerminkan TS: baris TS - 27 = baris MC O + 25 - 27)."""
    return {j: r + P["mc_off"] - 2 for j, r in P["pola"].items()}


BLOK_TERAKHIR = None  # {"sheet", "kolom": [(c1, c2)], "area": [...], "semua"} dari buat() terakhir


def buat(ts, data, path_out, isi="draf", template=ll.TEMPLATE, mesin=None, log=print, logo_opd=None,
         logo_konsultan=None, kop_kontraktor=None, simpan_db=False, nama_sheet=SHEET, link=False, pilih=None):
    """link=True (disimpan ke file yang sama dengan sheet TS): no, uraian, volume, satuan, bobot & rencana kumulatif
    = rumus link ke sheet TS. pilih = nomor minggu yang dibuat (None = semua): blok semua minggu tetap disusun (rumus
    's/d minggu lalu' bersambung) tetapi sampul & area cetak hanya minggu terpilih; BLOK_TERAKHIR mencatat kolom blok
    terpilih supaya kantor.gabung_ke hanya memperbarui blok itu di sheet Mingguan yang sudah ada."""
    global BLOK_TERAKHIR
    import kantor
    import sampul
    from openpyxl.utils import get_column_letter as L
    minggu = ts["minggu"]
    N = len(minggu)
    if not N:
        raise SystemExit("Sheet TS tidak punya kolom minggu.")
    baris = jd.dengan_pemisah([b for b in ts["baris"] if b["jenis"] in ("grup", "subgrup", "induk", "item",
                                                                      "subitem")], ikut_baris=True)
    data = dict(ll.DATA_KOSONG, **{k: v for k, v in (data or {}).items() if v not in (None, "")})
    P = ll.pola_template(template)
    pola = _pola_mingguan(P)
    wv = P["_wv"][SHEET]
    b_judul = next(r for r in range(1, 40) if ll._t(wv.cell(r, 2).value).upper() == "NO")      # 12
    i_awal = b_judul + 5                                                                     # 17
    b_jumlah = next(r for r in range(i_awal, wv.max_row + 1) if ll._t(wv.cell(r, 8).value).upper() == "JUMLAH")
    i_akhir = b_jumlah - 2                                                                   # 82
    r_ren = next(r for r in range(b_jumlah, b_jumlah + 6)
                 if ll._t(wv.cell(r, K0 + 2).value).upper() == "RENCANA")                     # 86
    r_ttd = next(r for r in range(r_ren, wv.max_row + 1) if "DIBUAT" in ll._t(wv.cell(r, K0 + 2).value).upper())
    r_akhir = wv.max_row
    d = len(baris) - (i_akhir - i_awal + 1)

    os.makedirs(os.path.dirname(os.path.abspath(path_out)) or ".", exist_ok=True)
    shutil.copy(template, path_out)
    t0 = time.time()
    k = kantor.buka(path_out, mesin)
    log(f"  mengisi template dengan {k.nama} ...")

    def tahap(nm):
        log(f"  - {nm} ({time.time() - t0:.0f} dtk)")
    try:
        ll.isi_database(k, P, data)
        if link and not all(b.get("r") for b in baris if b["jenis"] != "kosong"):
            link = False
        if link and ts["sheet"] not in k.sheets():  # mis. 'TS Add': tempat rujukan di file sementara
            k.tambah_sheet(ts["sheet"])
        # 1. blok minggu (sisip/hapus di DALAM K..BC) sebelum baris pola disalin
        if N < N_TEMPLATE:
            k.hapus_kolom(SHEET, K0 + N * LEBAR, (N_TEMPLATE - N) * LEBAR)
        elif N > N_TEMPLATE:
            c_akhir = K0 + (N_TEMPLATE - 1) * LEBAR          # awal blok terakhir template
            k.sisip_kolom(SHEET, c_akhir, (N - N_TEMPLATE) * LEBAR)
            for i in range(N - N_TEMPLATE):
                k.salin_blok(SHEET, 1, c_akhir - LEBAR, r_akhir, c_akhir - 1, SHEET, 1, c_akhir + i * LEBAR)
        kol_akhir = K0 + N * LEBAR - 1
        tahap(f"{N} blok minggu")
        # 2. pola baris & ukuran blok baris
        k.tambah_sheet("_pola")
        urut = ["grup", "subgrup", "induk", "item", "subitem"]
        for i, j in enumerate(urut):
            k.salin_baris(SHEET, pola.get(j, pola["item"]), "_pola", i + 1)
        if d > 0:
            k.sisip_baris(SHEET, i_awal + 2, d)
        elif d < 0:
            k.hapus_baris(SHEET, i_awal + 2, -d)
        i_akhir2, b_jumlah2, r_ren2, r_ttd2 = i_akhir + d, b_jumlah + d, r_ren + d, r_ttd + d
        tahap(f"ukuran blok diubah ({d:+d} baris)")
        # 3. baris item
        n_isi = 0
        for i, b in enumerate(baris):
            r = i_awal + i
            j = b["jenis"]
            k.salin_baris("_pola", urut.index("induk" if j == "kosong" else j) + 1, SHEET, r)
            kiri = [None] * 9  # B..J
            if j == "kosong":  # pemisah antar pekerjaan
                pass
            elif link:
                T = lambda c: ll.sel(ts["sheet"], c, b["r"])  # noqa: E731
                kiri[0], kiri[1] = ll.link(T("B")), ll.link(T("C"))
                kiri[2] = ll.link(T("D")) if j == "subitem" else None  # D kosong: uraian di C meluber
                if j in ("item", "subitem"):
                    kt = ts.get("kol") or {}
                    kiri[6], kiri[7], kiri[8] = (ll.link(T(kt.get("vol", "G"))), ll.link(T(kt.get("sat", "H"))),
                                                 ll.link(T(kt.get("bobot", "J"))))
            else:
                if j == "subitem":
                    kiri[1], kiri[2] = "-", b["uraian"]
                else:
                    kiri[0] = int(b["no"]) if j == "item" and str(b["no"]).isdigit() else b["no"]
                    kiri[1] = b["uraian"]
                if j in ("item", "subitem"):
                    kiri[6], kiri[7], kiri[8] = b.get("vol"), b.get("sat") or None, b.get("bobot")
            k.tulis_baris(SHEET, r, 2, kiri)
            kanan = [None] * (N * LEBAR)
            if j in ("item", "subitem"):
                vol_mg = (list(b.get("vol_data") or [None] * N) if isi == "data"
                          else volume_draf(b, N) if isi == "draf" else [None] * N)
                if isi == "draf" and link and not b.get("awal") and len(ts.get("kol_mg") or []) >= N:
                    # draf = RUMUS dari rencana TS (volume x bobot minggu itu / bobot item): bobot minggu yang digeser
                    # manual di sheet TS ikut menggeser draf Mingguan (lalu Bulanan & Realisasi Pelaksanaan)
                    kt = ts.get("kol") or {}
                    tv, tb = ll.sel(ts["sheet"], kt.get("vol", "G"), b["r"]), ll.sel(ts["sheet"], kt.get("bobot", "J"), b["r"])
                    vol_mg = [(lambda tw: f'=IF(OR(N({tw})=0,N({tb})=0),"",ROUND(N({tv})*N({tw})/N({tb}),3))')(
                        ll.sel(ts["sheet"], L(ts["kol_mg"][w]), b["r"])) for w in range(N)]
                for w in range(N):
                    c = K0 + w * LEBAR
                    C = [L(c + x) for x in range(LEBAR)]
                    kanan[w * LEBAR + 0] = f"={L(c - LEBAR + 2)}{r}" if w else b.get("awal")
                    kanan[w * LEBAR + 1] = vol_mg[w]
                    kanan[w * LEBAR + 2] = f'=IF(N({C[0]}{r})+N({C[1]}{r})=0," ",N({C[0]}{r})+N({C[1]}{r}))'
                    kanan[w * LEBAR + 3] = f"=IFERROR({C[2]}{r}/$H{r}*100,\" \")"
                    kanan[w * LEBAR + 4] = f"=IFERROR({C[3]}{r}*$J{r}/100,\" \")"
                    n_isi += 1 if vol_mg[w] not in (None, "", 0) else 0
            k.tulis_baris(SHEET, r, K0, kanan)
        k.tampilkan_baris(SHEET, i_awal, i_akhir2 + 1)
        k.hapus_sheet("_pola")
        tahap(f"{len(baris)} baris item" + (f", {n_isi} isian volume draf dari kurva S" if isi == "draf" else ""))
        if ts.get("path"):  # format baris (tebal, rata/indent, tinggi, sembunyi) mengikuti Time Schedule
            import kantor
            from openpyxl.utils import column_index_from_string as ci
            kt = ts.get("kol") or {}
            ks = [(2, 2), (3, 3), (4, 4), (ci(kt.get("vol", "G")), 8), (ci(kt.get("sat", "H")), 9),
                  (ci(kt.get("bobot", "J")), 10)]
            pas = [(i_awal + i, b.get("r")) for i, b in enumerate(baris) if b["jenis"] != "kosong" and b.get("r")]
            celah = [i_awal + i for i, b in enumerate(baris) if b["jenis"] == "kosong"]
            n_f = kantor.ikut_format(k, SHEET, ts["path"], ts["sheet"], pas, ks, log, celah=celah)
            tahap(f"format {n_f} baris mengikuti '{ts['sheet']}'")
        # 4. kepala minggu, jumlah, rencana / realisasi / deviasi
        tata = ll.tata_db(k)
        for w, (n, a, b_) in enumerate(minggu):
            c = K0 + w * LEBAR
            ln = ll.link_periode(tata, data, "minggu", n, a, b_)  # link ke tabel minggu Database bila sama
            k.tulis(SHEET, b_judul - 7, c + 2, f"MINGGU {ROMAWI[n] if n < len(ROMAWI) else n}")
            k.tulis(SHEET, b_judul - 6, c + 2, f"={ln[0]}" if ln else a)
            k.tulis(SHEET, b_judul - 5, c + 2, "s/d")
            k.tulis(SHEET, b_judul - 4, c + 2, f"={ln[1]}" if ln else b_)
            k.tulis(SHEET, b_jumlah2, c + 4, f"=SUM({L(c + 4)}{i_awal}:{L(c + 4)}{i_akhir2 + 1})")
            k.tulis(SHEET, r_ren2, c + 2, "RENCANA")
            if link and ts.get("r_kum") and w < len(ts.get("kol_mg") or []):  # rencana = link kumulatif TS
                k.tulis(SHEET, r_ren2, c + 4, f"={ll.sel(ts['sheet'], ts['kol_mg'][w], ts['r_kum'])}")
            else:
                k.tulis(SHEET, r_ren2, c + 4, round(ts["kumulatif"][w], 3) if w < len(ts["kumulatif"]) else None)
            k.tulis(SHEET, r_ren2 + 1, c + 2, "REALISASI")
            k.tulis(SHEET, r_ren2 + 1, c + 4, f"={L(c + 4)}{b_jumlah2}")
            k.tulis(SHEET, r_ren2 + 2, c + 2, "DEVIASI")
            k.tulis(SHEET, r_ren2 + 2, c + 4, f"={L(c + 4)}{r_ren2 + 1}-{L(c + 4)}{r_ren2}")
        k.tulis(SHEET, b_jumlah2, 10, f"=SUM(J{i_awal}:J{i_akhir2 + 1})")
        tahap("kepala minggu & rencana/realisasi")
        # 5. bekukan rujukan ke sheet lain (kop, tanda tangan)
        tetap = set(range(i_awal, i_akhir2 + 2)) | {b_jumlah2, r_ren2, r_ren2 + 1, r_ren2 + 2}
        sampul.bekukan(k, SHEET, 1, 1, r_ttd2 + 12, kol_akhir, lewati=tetap)
        # konsultan (template merujuk nama range 'pengawas' yang tidak ada)
        for rr in range(r_ttd2, r_ttd2 + 3):
            if ll._t(k.baca(SHEET, rr, 5)).upper().startswith("KONSULTAN"):
                k.tulis(SHEET, rr + 1, 5, f"=UPPER({ll.db_ref('konsultan')})")
        # penanda tangan konsultan: Team Leader bila ada di Database, selain itu Inspector (Inspector: laporan harian)
        tl, ins = ll.db_ref("teamleader"), ll.db_ref("inspector")
        for rr in range(r_ttd2, r_ttd2 + 12):
            if ll._t(k.baca(SHEET, rr, 5)).upper() in ("INSPECTOR", "TEAM LEADER"):
                k.tulis(SHEET, rr - 1, 5, f'=IF({tl}="",{ins},{tl})')
                k.tulis(SHEET, rr, 5, f'=IF({tl}="","Inspector","Team Leader")')
                break
        tahap("rujukan dibekukan")
        # 6. cetak: 1 minggu per halaman (kolom A:J diulang), seluruh blok baris
        k.pemisah_halaman(SHEET, [])  # buang pemisah manual template (baris 73)
        k.pemisah_kolom(SHEET, [K0 + w * LEBAR for w in range(1, N)])
        # skala: kolom A:J + 1 blok minggu selebar 1 halaman; setinggi 1 halaman bila baris <= 80
        lebar = k.posisi_kolom(SHEET, K0 + LEBAR) - k.posisi_kolom(SHEET, 1)
        tinggi = k.posisi_baris(SHEET, r_ttd2 + 8) - k.posisi_baris(SHEET, 1) if len(baris) <= 80 else 0
        pct = k.skala_muat(SHEET, lebar, tinggi)
        tahap(f"cetak: 1 minggu per halaman, skala {pct}%")
        dipilih = [w for w, (n, _, _) in enumerate(minggu) if pilih is None or n in pilih]
        kolom = [(K0 + w * LEBAR, K0 + w * LEBAR + LEBAR - 1) for w in dipilih]
        if len(dipilih) == N:
            k.area_cetak(SHEET, 1, 1, r_ttd2 + 7, kol_akhir)
            area = [(1, 1, r_ttd2 + 7, kol_akhir)]
        else:  # hanya blok minggu terpilih (kolom A:J ikut tercetak sebagai judul kolom berulang)
            area = [(1, c1, r_ttd2 + 7, c2) for c1, c2 in kolom]
            k.area_cetak_banyak(SHEET, area)
            tahap("minggu dibuat: " + ", ".join(ROMAWI[minggu[w][0]] if minggu[w][0] < len(ROMAWI) else
                                                 str(minggu[w][0]) for w in dipilih))
        BLOK_TERAKHIR = {"sheet": nama_sheet, "kolom": kolom, "area": area, "semua": len(dipilih) == N}
        # 7. sampul tiap minggu terpilih, lalu hanya COVER + Mingguan
        sampul.bangun(k, [{"jenis": "mingguan", "no": ROMAWI[n] if n < len(ROMAWI) else str(n),
                           "mulai": a.isoformat(), "akhir": b_.isoformat()} for w, (n, a, b_) in enumerate(minggu)
                          if w in dipilih],
                      data, logo_opd, logo_konsultan, kop_kontraktor, log)
        if nama_sheet != SHEET:
            k.ganti_nama_sheet(SHEET, nama_sheet)
        for s in k.sheets():
            if s not in (nama_sheet, sampul.SHEET, ts["sheet"] if link else None) and s != "Database":  # rujukan link
                k.hapus_sheet(s)
        k.simpan(path_out)
        tahap("disimpan")
    finally:
        k.tutup()
    return path_out


def _kunci(s):
    import re
    return re.sub(r"[^a-z0-9]+", " ", str(s or "").lower()).strip()


def potong_addendum(path, ts, log=print):
    """TS Add -> minggu mulai addendum saja; tiap item diberi 'awal' = s/d minggu sebelum addendum di Mingguan."""
    import cco
    pn = cco.baca_penanda(path)
    if not pn or not pn.get("mulai"):
        raise SystemExit("Sheet CCO (dengan tanggal mulai addendum) tidak ada di file itu. Buat CCO / Addendum dulu.")
    mulai = pn["mulai"]
    w = next((i for i, (_, a, b) in enumerate(ts["minggu"]) if a <= mulai <= b), None)
    if w is None:
        raise SystemExit(f"Tanggal addendum {mulai:%d/%m/%Y} di luar minggu TS Add.")
    awal = {}
    if w > 0:
        mg = jd.baca_mingguan(path)
        it_mg = [b for b in mg["baris"] if b["jenis"] in ("item", "subitem")]
        wi = next((i for i, (n, *_) in enumerate(mg["minggu"]) if n == ts["minggu"][w - 1][0]), len(mg["minggu"]) - 1)
        j = 0
        for i, b in enumerate(x for x in ts["baris"] if x["jenis"] in ("item", "subitem")):
            k_ = _kunci(b["uraian"])
            cocok = next((m for m in range(j, min(j + 15, len(it_mg))) if _kunci(it_mg[m]["uraian"]) == k_), None)
            if cocok is not None:
                awal[i] = it_mg[cocok]["sd"][wi] if wi < len(it_mg[cocok]["sd"]) else 0
                j = cocok + 1
        log(f"  addendum mulai {mulai:%d/%m/%Y} = minggu {ROMAWI[ts['minggu'][w][0]]}; s/d minggu "
            f"{ROMAWI[ts['minggu'][w - 1][0]]} dari sheet '{mg['sheet']}' ({len(awal)} item cocok)")
    lebih = [(b["uraian"], awal[i], b["vol"]) for i, b in enumerate(x for x in ts["baris"]
                                                               if x["jenis"] in ("item", "subitem"))
             if awal.get(i) and b.get("vol") is not None and awal[i] > b["vol"] + 1e-9]
    for ur, sd, vol in lebih[:10]:
        log(f"  * progres sebelum addendum ({sd:g}) melebihi volume CCO ({vol:g}): {ur[:50]} — periksa volume CCO")
    baris = []
    i = 0
    for b in ts["baris"]:
        b = dict(b)
        if b["jenis"] in ("item", "subitem"):
            b["mg"] = (b.get("mg") or [])[w:]
            b["awal"] = round(awal.get(i, 0) or 0, 4) or None
            i += 1
        baris.append(b)
    return {"sheet": ts["sheet"], "minggu": ts["minggu"][w:], "baris": baris, "kumulatif": ts["kumulatif"][w:],
            "r_kum": ts.get("r_kum"), "kol_mg": (ts.get("kol_mg") or [])[w:], "kol": ts.get("kol") or {},
            "path": ts.get("path")}


def pasang_volume(ts, simpan):
    """Volume 'dalam minggu ini' tersimpan ([{uraian, dalam: {minggu: vol}}]) -> b['vol_data'] tiap item TS
    (dicocokkan urutan & uraian; minggu = nomor minggu TS)."""
    nomor = [n for n, _, _ in ts["minggu"]]
    item = [b for b in ts["baris"] if b["jenis"] in ("item", "subitem")]
    n = 0
    for ib, il in jd.cocokkan(item, simpan):
        dalam = {int(w): v for w, v in (simpan[il].get("dalam") or {}).items() if v not in (None, "", 0)}
        item[ib]["vol_data"] = [dalam.get(w) for w in nomor]
        n += 1 if dalam else 0
    return n


def main():
    import argparse
    ap = argparse.ArgumentParser(description="Buat Laporan Mingguan dari sheet TS (Kurva S)")
    ap.add_argument("file", help="file Excel berisi sheet TS (dan Database bila ada)")
    ap.add_argument("--sheet-ts", default="")
    ap.add_argument("--output", required=True)
    ap.add_argument("--isi", default="draf", choices=["draf", "kosong", "data"],
                    help="draf = volume 'dalam minggu ini' dari rencana kurva S; kosong = diisi sendiri")
    ap.add_argument("--data", default="", help="JSON data kontrak tambahan (form app)")
    ap.add_argument("--volume", default="", help="--isi data: JSON [{uraian, dalam: {minggu: volume}}] dari data proyek")
    ap.add_argument("--add", action="store_true",
                    help="Mingguan Add: dari TS Add (CCO), mulai minggu addendum; s/d lalu dari sheet Mingguan")
    ap.add_argument("--minggu", default="semua", help="minggu yang dibuat: 5, 3-5, 1,3,5, terakhir, semua")
    ap.add_argument("--gabung-ke", default="")
    ap.add_argument("--mesin", default="", choices=["", "excel", "libre"])
    ap.add_argument("--kop-dinas", "--logo-opd", dest="logo_opd", default="", help="gambar kop dinas (cover)")
    ap.add_argument("--kop-pengawas", "--logo-konsultan", dest="logo_konsultan", default="",
                    help="gambar kop konsultan pengawas (cover)")
    ap.add_argument("--kop-kontraktor", default="")
    a = ap.parse_args()
    ts = jd.baca_ts(a.file, a.sheet_ts or None, add=a.add)
    nama_sheet = SHEET
    if a.add:
        ts = potong_addendum(a.file, ts)
        nama_sheet = SHEET + " Add"
    data = {}
    if a.data and os.path.exists(a.data) and os.path.getsize(a.data):
        with open(a.data, encoding="utf-8") as f:
            data.update({k: v for k, v in json.load(f).items() if v not in (None, "")})
    data.update({k: (v.isoformat() if hasattr(v, "isoformat") else v)
                 for k, v in jd.data_database(a.file).items() if v not in (None, "")})
    if a.isi == "data":
        if not (a.volume and os.path.exists(a.volume)):
            raise SystemExit("--isi data butuh --volume JSON.")
        with open(a.volume, encoding="utf-8") as f:
            n = pasang_volume(ts, json.load(f))
        print(f"Volume 'dalam minggu ini' dari data proyek: {n} item")
    n_item = sum(1 for b in ts["baris"] if b["jenis"] in ("item", "subitem"))
    print(f"TS '{ts['sheet']}': {len(ts['minggu'])} minggu, {n_item} item; isi 'dalam minggu ini': {a.isi}")
    pilih = set(bl.pilih_periode(a.minggu or "semua", [n for n, _, _ in ts["minggu"]]))
    if not pilih:
        raise SystemExit(f"Minggu '{a.minggu}' tidak ada di TS (minggu "
                         f"{ts['minggu'][0][0]}-{ts['minggu'][-1][0]}).")
    buat(ts, data, a.output, a.isi, mesin=a.mesin or None, logo_opd=a.logo_opd or None,
         logo_konsultan=a.logo_konsultan or None, kop_kontraktor=a.kop_kontraktor or None, simpan_db=not a.gabung_ke,
         nama_sheet=nama_sheet, link=bool(a.gabung_ke), pilih=pilih)
    if a.gabung_ke:
        import kantor
        blok = None if BLOK_TERAKHIR["semua"] else {nama_sheet: BLOK_TERAKHIR}
        kantor.gabung_ke(a.gabung_ke, a.output, ["COVER", nama_sheet], a.mesin or None,
                         sampul=__import__("sampul").TERAKHIR, blok=blok)
        os.remove(a.output)
        print(f"Selesai: {a.gabung_ke}")
    else:
        print(f"Selesai: {a.output}")


if __name__ == "__main__":
    main()
