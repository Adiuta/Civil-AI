#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Buat Laporan Bulanan: rekap Laporan Mingguan tiap 4 minggu (bulan I = minggu 1-4, II = 5-8, ... sampai selesai),
satu sheet per bulan ('Bulanan I', 'Bulanan II', ...) dari sheet 'Bulanan ppk lama' template (1 PPK; bila pejabat
berganti, ubah manual di Excel) + sampul tiap bulan.

Per item: s/d bulan lalu | dalam bulan ini (jumlah volume 'dalam minggu ini' minggu-minggu bulan itu) |
s/d bulan ini | % s/d bulan ini | % thd bobot (rumus). RENCANA = rencana kumulatif minggu terakhir bulan itu
(dari Mingguan), REALISASI = jumlah % thd bobot, DEVIASI = selisihnya. Angka volume diambil dari Mingguan saat
dibuat: bila Mingguan diubah, buat ulang Bulanan.

CLI:  python bulanan.py FILE_DENGAN_MINGGUAN.xlsx --output HASIL.xlsx [--gabung-ke FILE]
"""
import json
import os
import shutil
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import jadwal as jd  # noqa: E402
import laporan_lengkap as ll  # noqa: E402

SHEET_TPL = "Bulanan ppk lama"
K0 = 11            # K: s/d bulan lalu
MINGGU_PER_BULAN = 4
ROMAWI = jd.ROMAWI


def kelompok_dari(mg, awalan="Bulanan", minggu_min=None, minggu_maks=None):
    """Satu kelompok laporan bulanan dari hasil baca_mingguan: baris dengan 'dalam' {no minggu: volume},
    bulan [(no bulan, [no minggu])], tanggal & rencana per no minggu."""
    nomor = [n for n, *_ in mg["minggu"]]
    baris = []
    for b in mg["baris"]:
        b = dict(b)
        if b["jenis"] in ("item", "subitem"):
            b["dalam"] = {n: v for n, v in zip(nomor, b["dalam"])}
            # sel 'dalam minggu ini' tiap minggu di sheet Mingguan (untuk rumus link)
            b["sel"] = {n: ll.sel(mg["sheet"], c + 1, b["r"]) for n, _, _, c in mg["minggu"]} if b.get("r") else {}
        baris.append(b)
    pakai = [n for n in nomor if (minggu_min is None or n >= minggu_min) and (minggu_maks is None or n <= minggu_maks)]
    bulan = {}
    for n in pakai:
        bulan.setdefault((n - 1) // MINGGU_PER_BULAN + 1, []).append(n)
    return {"baris": baris, "bulan": sorted(bulan.items()), "awalan": awalan, "sheet": mg["sheet"],
            "path": mg.get("path"),
            "tanggal": {n: (a_, b_) for n, a_, b_, _ in mg["minggu"]},
            "rencana": {n: v for n, v in zip(nomor, mg["rencana"])},
            "sel_ren": {n: ll.sel(mg["sheet"], c + 4, mg["r_ren"]) for n, _, _, c in mg["minggu"]}
            if mg.get("r_ren") else {}}


def bulan_dari(mg):
    """[(no_bulan, [indeks minggu])] kelipatan 4 minggu sampai minggu terakhir (kompatibel)."""
    n = len(mg["minggu"])
    return [(i // MINGGU_PER_BULAN + 1, list(range(i, min(i + MINGGU_PER_BULAN, n))))
            for i in range(0, n, MINGGU_PER_BULAN)]


def kelompok_addendum(path, log=print):
    """Dengan addendum: [kelompok MC-0 (bulan sebelum bulan addendum), kelompok CCO (bulan addendum dst.)]."""
    import re
    pre = jd.baca_mingguan(path, "Mingguan")
    add = jd.baca_mingguan(path, "Mingguan Add")
    w_add = add["minggu"][0][0]
    m_add = (w_add - 1) // MINGGU_PER_BULAN + 1
    kel = []
    if m_add > 1:
        kel.append(kelompok_dari(pre, "Bulanan", minggu_maks=(m_add - 1) * MINGGU_PER_BULAN))
    k2 = kelompok_dari(add, "Bulanan Add")
    # minggu sebelum addendum (di bulan addendum & sebelumnya) dari Mingguan, item dicocokkan menurut uraian
    kunci = lambda s_: re.sub(r"[^a-z0-9]+", " ", str(s_ or "").lower()).strip()  # noqa: E731
    it_pre = [b for b in pre["baris"] if b["jenis"] in ("item", "subitem")]
    no_pre = [n for n, *_ in pre["minggu"] if n < w_add]
    j = 0
    for b in k2["baris"]:
        if b["jenis"] not in ("item", "subitem"):
            continue
        c = next((m for m in range(j, min(j + 15, len(it_pre))) if kunci(it_pre[m]["uraian"]) == kunci(b["uraian"])),
                 None)
        if c is not None:
            for i, (n, _, _, kol) in enumerate(pre["minggu"]):
                if n in no_pre:
                    b["dalam"][n] = it_pre[c]["dalam"][i]
                    if it_pre[c].get("r"):
                        b.setdefault("sel", {})[n] = ll.sel(pre["sheet"], kol + 1, it_pre[c]["r"])
            j = c + 1
    for n, a_, b_, kol in pre["minggu"]:
        if n < w_add:
            k2["tanggal"].setdefault(n, (a_, b_))
            if pre.get("r_ren"):
                k2["sel_ren"].setdefault(n, ll.sel(pre["sheet"], kol + 4, pre["r_ren"]))
    bulan = {}
    for n in sorted(k2["tanggal"]):
        if (n - 1) // MINGGU_PER_BULAN + 1 >= m_add:
            bulan.setdefault((n - 1) // MINGGU_PER_BULAN + 1, []).append(n)
    k2["bulan"] = sorted(bulan.items())
    kel.append(k2)
    log(f"  addendum mulai minggu {ROMAWI[w_add]} (bulan {ROMAWI[m_add]}): bulan " +
        ", ".join(f"{ROMAWI[nb]}" for nb, _ in kel[0]["bulan"]) + " dari Mingguan" +
        ("; bulan " + ", ".join(ROMAWI[nb] for nb, _ in k2["bulan"]) + " dari Mingguan Add (item CCO)"
         if len(kel) > 1 else " (item CCO)"))
    return kel


def _jumlah(minggu, b):
    """Rumus jumlah volume beberapa minggu dari sel 'dalam minggu ini' di Mingguan (minggu tanpa sel: nilainya)."""
    bag = [f"N({b['sel'][n]})" for n in minggu if n in b.get("sel", {})]
    tetap = sum(b["dalam"].get(n, 0) or 0 for n in minggu if n not in b.get("sel", {}))
    if tetap:
        bag.append(f"{tetap:.10g}")
    if not bag:
        return None
    e = "+".join(bag)
    return f'=IF(({e})=0," ",{e})'


def buat(kelompok, data, path_out, template=ll.TEMPLATE, mesin=None, log=print, logo_opd=None, logo_konsultan=None,
         kop_kontraktor=None, simpan_db=False, link=False):
    """link=True (disimpan ke file yang sama dengan sheet Mingguan): no, uraian, volume, satuan, bobot, volume bulan
    lalu / bulan ini (jumlah sel minggu) & rencana = rumus link ke sheet Mingguan."""
    """kelompok: daftar hasil kelompok_dari / kelompok_addendum (tiap kelompok berbaris sendiri)."""
    import kantor
    import sampul
    from openpyxl.utils import get_column_letter as L
    data = dict(ll.DATA_KOSONG, **{k: v for k, v in (data or {}).items() if v not in (None, "")})
    P = ll.pola_template(template)
    pola = {j: r + P["mc_off"] - 2 for j, r in P["pola"].items()}  # sama dengan Mingguan
    wv = P["_wv"][SHEET_TPL]
    b_judul = next(r for r in range(1, 40) if ll._t(wv.cell(r, 2).value).upper() == "NO")      # 12
    i_awal = b_judul + 5                                                                     # 17
    b_jumlah = next(r for r in range(i_awal, wv.max_row + 1) if ll._t(wv.cell(r, 8).value).upper() == "JUMLAH")
    i_akhir = b_jumlah - 2
    r_ren = next(r for r in range(b_jumlah, b_jumlah + 6) if ll._t(wv.cell(r, 13).value).upper() == "RENCANA")
    r_ttd = next(r for r in range(r_ren, wv.max_row + 1) if "MENGETAHUI" in ll._t(wv.cell(r, 4).value).upper())

    os.makedirs(os.path.dirname(os.path.abspath(path_out)) or ".", exist_ok=True)
    shutil.copy(template, path_out)
    t0 = time.time()
    k = kantor.buka(path_out, mesin)
    log(f"  mengisi template dengan {k.nama} ...")

    def tahap(nm):
        log(f"  - {nm} ({time.time() - t0:.0f} dtk)")
    nama_sheet, sampul_ = [], []
    try:
        ll.isi_database(k, P, data)
        tata = ll.tata_db(k)
        if link and not all(b.get("r") for kel in kelompok for b in kel["baris"] if b["jenis"] != "kosong"):
            link = False
        sumber = {kel["sheet"] for kel in kelompok if kel.get("sheet")} | \
            {x.split("'!")[0].strip("'").replace("''", "'") for kel in kelompok for b in kel["baris"]
             for x in (b.get("sel") or {}).values()}
        for s_ in sorted(sumber) if link else []:  # tempat rujukan di file sementara (mis. 'Mingguan Add')
            if s_ not in k.sheets():
                k.tambah_sheet(s_)
        k.tambah_sheet("_pola")
        urut = ["grup", "subgrup", "induk", "item", "subitem"]
        for i, j in enumerate(urut):
            k.salin_baris(SHEET_TPL, pola.get(j, pola["item"]), "_pola", i + 1)
        for ki, kel in enumerate(kelompok):
            sh = f"_tpl{ki}"
            k.salin_sheet(SHEET_TPL, sh)
            baris = jd.dengan_pemisah([b for b in kel["baris"] if b["jenis"] in urut], ikut_baris=True)
            d = len(baris) - (i_akhir - i_awal + 1)
            # 1. kerangka baris (sama untuk semua bulan kelompok ini)
            if d > 0:
                k.sisip_baris(sh, i_awal + 2, d)
            elif d < 0:
                k.hapus_baris(sh, i_awal + 2, -d)
            i_akhir2, b_jumlah2, r_ren2, r_ttd2 = i_akhir + d, b_jumlah + d, r_ren + d, r_ttd + d
            for i, b in enumerate(baris):
                r = i_awal + i
                j = b["jenis"]
                k.salin_baris("_pola", urut.index("induk" if j == "kosong" else j) + 1, sh, r)
                kiri = [None] * 9
                if j == "kosong":  # pemisah antar pekerjaan
                    pass
                elif link:  # no, uraian, volume, satuan, bobot = link ke sheet Mingguan
                    M_ = lambda c: ll.sel(kel["sheet"], c, b["r"])  # noqa: E731
                    kiri[0], kiri[1] = ll.link(M_("B")), ll.link(M_("C"))
                    kiri[2] = ll.link(M_("D")) if j == "subitem" else None  # D kosong: uraian di C meluber
                    if j in ("item", "subitem"):
                        kiri[6], kiri[7], kiri[8] = ll.link(M_("H")), ll.link(M_("I")), ll.link(M_("J"))
                elif j == "subitem":
                    kiri[1], kiri[2] = "-", b["uraian"]
                else:
                    kiri[0] = int(b["no"]) if j == "item" and str(b["no"]).isdigit() else b["no"]
                    kiri[1] = b["uraian"]
                if not link and j in ("item", "subitem"):
                    kiri[6], kiri[7], kiri[8] = b.get("vol"), b.get("sat") or None, b.get("bobot")
                k.tulis_baris(sh, r, 2, kiri)
                k.kosongkan(sh, r, K0, r, K0 + 4)
            k.tampilkan_baris(sh, i_awal, i_akhir2 + 1)
            if kel.get("path"):  # format baris (tebal, rata/indent, tinggi, sembunyi) mengikuti sheet Mingguan
                pas = [(i_awal + i, b.get("r") or b.get("r_sumber")) for i, b in enumerate(baris)
                       if (b.get("r") and b["jenis"] != "kosong") or b.get("r_sumber")]
                celah = [i_awal + i for i, b in enumerate(baris) if b["jenis"] == "kosong" and not b.get("r_sumber")]
                n_f = kantor.ikut_format(k, sh, kel["path"], kel["sheet"], pas,
                                         [(c, c) for c in (2, 3, 4, 8, 9, 10)], log, celah=celah)
                tahap(f"format {n_f} baris mengikuti '{kel['sheet']}'")
            k.tulis(sh, b_jumlah2, 10, f"=SUM(J{i_awal}:J{i_akhir2 + 1})")
            k.tulis(sh, b_jumlah2, K0 + 4, f"=SUM({L(K0 + 4)}{i_awal}:{L(K0 + 4)}{i_akhir2 + 1})")
            for rr, lb in ((r_ren2, "RENCANA"), (r_ren2 + 1, "REALISASI"), (r_ren2 + 2, "DEVIASI")):
                k.tulis(sh, rr, 13, lb)
            k.tulis(sh, r_ren2 + 1, K0 + 4, f"={L(K0 + 4)}{b_jumlah2}")
            k.tulis(sh, r_ren2 + 2, K0 + 4, f"={L(K0 + 4)}{r_ren2 + 1}-{L(K0 + 4)}{r_ren2}")
            # 2. bekukan kop & tanda tangan, skala 1 halaman
            tetap = set(range(i_awal, i_akhir2 + 2)) | {b_jumlah2, r_ren2, r_ren2 + 1, r_ren2 + 2}
            sampul.bekukan(k, sh, 1, 1, r_ttd2 + 10, K0 + 6, lewati=tetap)
            k.pemisah_halaman(sh, [])
            k.area_cetak(sh, 1, 1, r_ttd2 + 9, K0 + 4)
            lebar = k.posisi_kolom(sh, K0 + 5) - k.posisi_kolom(sh, 1)
            tinggi = k.posisi_baris(sh, r_ttd2 + 10) - k.posisi_baris(sh, 1) if len(baris) <= 80 else 0
            k.skala_muat(sh, lebar, tinggi)
            tahap(f"kerangka '{kel['awalan']}' {len(baris)} baris ({d:+d})")
            # 3. satu sheet per bulan
            items = [(i, b) for i, b in enumerate(baris) if b["jenis"] in ("item", "subitem")]
            sebelum = sh
            for nb, mgs in kel["bulan"]:
                nm = f"{kel['awalan']} {ROMAWI[nb] if nb < len(ROMAWI) else nb}"
                k.salin_sheet(sh, nm, sesudah=sebelum)
                sebelum = nm
                nama_sheet.append(nm)
                a, b_ = kel["tanggal"][mgs[0]][0], kel["tanggal"][mgs[-1]][1]
                k.tulis(nm, b_judul - 7, 13, f"BULAN {ROMAWI[nb] if nb < len(ROMAWI) else nb}")
                ln = ll.link_periode(tata, data, "bulan", nb, a, b_)  # link ke tabel bulan Database bila sama
                k.tulis(nm, b_judul - 6, 13, f"={ln[0]}" if ln else a)
                k.tulis(nm, b_judul - 5, 13, "s/d")
                k.tulis(nm, b_judul - 4, 13, f"={ln[1]}" if ln else b_)
                for i, b in items:
                    r = i_awal + i
                    if link:  # link: jumlah sel 'dalam minggu ini' di sheet Mingguan
                        lalu = _jumlah([n for n in b["dalam"] if n < mgs[0]], b)
                        ini = _jumlah(mgs, b)
                    else:
                        lalu = round(sum(v for n, v in b["dalam"].items() if n < mgs[0]), 4) or None
                        ini = round(sum(b["dalam"].get(n, 0) for n in mgs), 4) or None
                    k.tulis_baris(nm, r, K0, [lalu, ini,
                                              f'=IF(N(K{r})+N(L{r})=0," ",N(K{r})+N(L{r}))',
                                              f"=IFERROR(M{r}/$H{r}*100,\" \")",
                                              f"=IFERROR(N{r}*$J{r}/100,\" \")"])
                ren = kel["rencana"].get(mgs[-1])
                if link and kel.get("sel_ren", {}).get(mgs[-1]):
                    k.tulis(nm, r_ren2, K0 + 4, f"={kel['sel_ren'][mgs[-1]]}")
                else:
                    k.tulis(nm, r_ren2, K0 + 4, round(ren, 3) if isinstance(ren, (int, float)) else None)
                sampul_.append({"jenis": "bulanan", "no": ROMAWI[nb] if nb < len(ROMAWI) else str(nb),
                                "mulai": a.isoformat(), "akhir": b_.isoformat()})
            tahap(f"{len(kel['bulan'])} sheet {kel['awalan']}")
        # 4. sampul tiap bulan, lalu hanya COVER + sheet bulanan
        sampul.bangun(k, sampul_, data, logo_opd, logo_konsultan, kop_kontraktor, log)
        for s in k.sheets():
            if s not in nama_sheet and s != sampul.SHEET and s != "Database" and not (link and s in sumber):
                k.hapus_sheet(s)
        k.simpan(path_out)
        tahap("disimpan")
    finally:
        k.tutup()
    return ["COVER"] + nama_sheet


def main():
    import argparse
    ap = argparse.ArgumentParser(description="Buat Laporan Bulanan (rekap 4 minggu) dari sheet Mingguan")
    ap.add_argument("file", help="file Excel berisi sheet Mingguan (dan Database bila ada)")
    ap.add_argument("--sheet", default="")
    ap.add_argument("--output", required=True)
    ap.add_argument("--data", default="")
    ap.add_argument("--bulan", default="semua", help="bulan yang dibuat: 2, 1-3, 1,3, terakhir, semua")
    ap.add_argument("--gabung-ke", default="")
    ap.add_argument("--mesin", default="", choices=["", "excel", "libre"])
    ap.add_argument("--kop-dinas", "--logo-opd", dest="logo_opd", default="", help="gambar kop dinas (cover)")
    ap.add_argument("--kop-pengawas", "--logo-konsultan", dest="logo_konsultan", default="",
                    help="gambar kop konsultan pengawas (cover)")
    ap.add_argument("--kop-kontraktor", default="")
    a = ap.parse_args()
    import openpyxl
    nama = openpyxl.load_workbook(a.file, read_only=True).sheetnames
    if not a.sheet and any(n.strip().upper() == "MINGGUAN ADD" for n in nama):
        kelompok = kelompok_addendum(a.file)
    else:
        mg = jd.baca_mingguan(a.file, a.sheet or None)
        kelompok = [kelompok_dari(mg)]
    data = {}
    if a.data and os.path.exists(a.data) and os.path.getsize(a.data):
        with open(a.data, encoding="utf-8") as f:
            data.update({k: v for k, v in json.load(f).items() if v not in (None, "")})
    data.update({k: v for k, v in jd.data_database(a.file).items() if v not in (None, "")})
    # bulan terpilih saja (sheet bulan lain di file tujuan tidak disentuh)
    import buat_laporan as bl
    tersedia = sorted({n for kel in kelompok for n, _ in kel["bulan"]})
    pilih = set(bl.pilih_periode(a.bulan or "semua", tersedia))
    if not pilih:
        raise SystemExit(f"Bulan '{a.bulan}' tidak ada (bulan tersedia: " + ", ".join(ROMAWI[n] for n in tersedia) + ").")
    for kel in kelompok:
        kel["bulan"] = [(n, m) for n, m in kel["bulan"] if n in pilih]
    kelompok = [kel for kel in kelompok if kel["bulan"]]
    for kel in kelompok:
        print(f"{kel['awalan']}: " + ", ".join(f"bulan {ROMAWI[n]} = minggu {m[0]}-{m[-1]}" for n, m in kel["bulan"]))
    sheets = buat(kelompok, data, a.output, mesin=a.mesin or None, logo_opd=a.logo_opd or None,
                  logo_konsultan=a.logo_konsultan or None, kop_kontraktor=a.kop_kontraktor or None,
                  simpan_db=not a.gabung_ke, link=bool(a.gabung_ke))
    if a.gabung_ke:
        import kantor
        kantor.gabung_ke(a.gabung_ke, a.output, sheets, a.mesin or None, sampul=__import__("sampul").TERAKHIR)
        os.remove(a.output)
        print(f"Selesai: {a.gabung_ke}")
    else:
        print(f"Selesai: {a.output}")


if __name__ == "__main__":
    main()
