#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Laporan fisik LENGKAP dari template (format laporan fisik: Checklist, Database, COVER, RAB, BACKUP MC-0,
MC-0, BACKUP MC-100, MC-100, TS, Real Pel, Bulanan, Mingguan, Harian).

Tahap 1 (sekarang): proyek baru dari file RAB ->
  Database (data kontrak dari form), COVER (kop OPD, logo, nama kegiatan), RAB (struktur & harga dari file RAB,
  item tanpa analisa ditandai kuning), BACKUP MC-0 (sheet backup volume dari file RAB bila ada), MC-0.
  Baris disisipkan di template (rumus ikut bergeser) lewat Excel (Windows) atau LibreOffice (kantor.py).
Tahap 2-4 (menyusul): TS & jadwal, MC-100, Real Pel, Mingguan, Bulanan, Harian; addendum (CCO); perbarui laporan
lama.

CLI:
  python laporan_lengkap.py --rab RAB.xlsx --output HASIL.xlsx [--data data.json] [--bagian rab,mc0,...]
"""
import datetime as dt
import json
import os
import re
import shutil
import sys

import openpyxl
from openpyxl.formula.translate import Translator

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL_DIR = (getattr(sys, "_MEIPASS", "") if getattr(sys, "frozen", False) else os.path.dirname(HERE))
TEMPLATE = os.path.join(SKILL_DIR, "template", "TEMPLATE LAPORAN FISIK LENGKAP.xlsx")

ROMAWI = ["", "I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII", "XIII", "XIV", "XV", "XVI",
          "XVII", "XVIII", "XIX", "XX", "XXI", "XXII", "XXIII", "XXIV", "XXV"]

# bagian laporan -> sheet template. aktif = sudah bisa dibuat di tahap ini
BAGIAN = (
    ("cover", "Cover", ["COVER"], True),
    ("checklist", "Checklist kelengkapan", ["Checklist Kelengkapan"], True),
    ("database", "Database (data kontrak)", ["Database"], True),
    ("rab", "RAB", ["RAB "], True),
    ("backup0", "Backup MC-0", ["BACKUP MC-0"], True),
    ("mc0", "MC-0", ["MC O"], True),
    ("backup100", "Backup MC-100", ["BACKUP MC-100"], False),
    ("mc100", "MC-100", ["MC 100"], False),
    ("ts", "Time schedule (kurva S rencana)", ["TS"], False),
    ("realpel", "Realisasi pelaksanaan", ["Real Pel"], False),
    ("bulanan", "Laporan bulanan", ["Bulanan ppk lama", " ppk new"], False),
    ("mingguan", "Laporan mingguan", ["Mingguan"], False),
    ("harian", "Laporan harian", ["Harian"], False),
)
WAJIB = {"database"}  # sheet lain merujuk Database (nama range), selalu ikut

# label baris sheet Database (kolom B) -> kunci data form
DB_LABEL = (("KEGIATAN", "kegiatan"), ("SUB KEGIATAN", "subkegiatan"), ("PEKERJAAN", "pekerjaan"),
            ("LOKASI", "lokasi"), ("NO. SPK", "nospk"), ("TANGGAL SPK", "tglspk"), ("NILAI SPK", "nilaispk"),
            ("NO. SPMK", "nospmk"), ("TANGGAL SPMK", "tglspmk"), ("WAKTU PELAKSANAAN", "waktu"),
            ("TAHUN ANGGARAN", "tahun"), ("PENYEDIA/ KONTRAKTOR", "kontraktor"), ("PELAKSANA", "pelaksana"),
            ("K3", "k3"), ("KONSULTAN PENGAWAS", "konsultan"), ("TEAM LEADER", "teamleader"),
            ("INSPECTOR", "inspector"), ("PPK", "ppk"), ("NIP PPK", "nipppk"), ("PPTK", "pptk"),
            ("NIP PPTK", "nippptk"))
DATA_KOSONG = {k: "" for _, k in DB_LABEL}
DATA_KOSONG.update({"dirkontraktor": "", "dirkonsultan": "", "opd1": "", "opd2": "", "opd3": "",
                    "pemda": "", "dinas1": "", "dinas2": "", "alamat": "", "pagu": None, "satker": ""})


# MC-0: U = bobot persis (jumlah / real cost x 100), V = bobot 3 desimal yang dipakai TS & laporan (total tepat 100),
# W = V - U; kolom bantu AA = selisih pembulatan ROUND(U,3)-U (+ROW()*1E-12 pemecah seri), AB = ROUND(U,3).
# Baris REAL COST: AA = jumlah langkah 0,001 yang kurang (+) / lebih (-) supaya total = 100.
KOL_BOBOT, KOL_SELISIH, KOL_BULAT = 22, 27, 28


def rumus_bobot(r, a, tot):
    """Rumus bobot item (kolom V) baris r: ROUND(U,3), lalu +0,001 untuk K item dengan selisih pembulatan paling
    negatif (U dibulatkan ke bawah paling jauh, mendekati -0,0005) bila total kurang K x 0,001, atau -0,001 untuk
    item dengan selisih paling positif bila total lebih. Hasil: jumlah bobot tepat 100,000 dan tetap dinamis."""
    rng = f"$AA${a}:$AA${tot - 1}"
    k = f"$AA${tot}"
    return (f'=IF(N(U{r})=0," ",ROUND(N(U{r}),3)+IF({k}>0,IF(COUNTIF({rng},"<"&AA{r})<{k},0.001,0),'
            f'IF({k}<0,IF(COUNTIF({rng},">"&AA{r})<-{k},-0.001,0),0)))')


def _t(v):
    return " ".join(str(v).split()) if v is not None else ""


# ----------------------------------------------------------------- pola template (dibaca dengan openpyxl)
def pola_template(path=TEMPLATE):
    wf = openpyxl.load_workbook(path)
    wv = openpyxl.load_workbook(path, data_only=True)
    rab, mc = wv["RAB "], wv["MC O"]
    # blok RAB: dari baris sesudah nomor kolom (1 2 3 ...) sampai sebelum REAL COST
    awal = next(r for r in range(1, 40) if _t(rab.cell(r, 2).value) == "1" and _t(rab.cell(r, 4).value) == "2") + 1
    akhir = next(r for r in range(awal, rab.max_row + 1) if _t(rab.cell(r, 6).value).upper().startswith("REAL COST")) - 1
    pola = {}
    for r in range(awal, akhir + 1):
        b, c, d, f, g = (_t(rab.cell(r, k).value) for k in (2, 3, 4, 6, 7))
        if f.upper().startswith("JUMLAH"):
            pola.setdefault("jumlah", r)
        elif re.fullmatch(r"[IVX]+", b) and c and not g:
            pola.setdefault("grup", r)
        elif re.fullmatch(r"[IVX]+\.\d+", b) and c and not g:
            pola.setdefault("subgrup", r)
        elif c == "-" and d and g:
            pola.setdefault("subitem", r)
        elif b and c and g:
            pola.setdefault("item", r)
        elif b and c and not g:
            pola.setdefault("induk", r)
        elif not any((b, c, d, f, g)):
            pola.setdefault("kosong", r)
    # MC-0: baris yang merujuk 'RAB '!B<awal>
    mc_f = wf["MC O"]
    off = None
    for r in range(1, 60):
        f = mc_f.cell(r, 2).value
        if isinstance(f, str) and re.fullmatch(rf"='RAB '!B{awal}", f.replace("$", "")):
            off = r - awal
            break
    mc_akhir = next(r for r in range(awal + off, mc.max_row + 1)
                    if _t(mc.cell(r, 6).value).upper().startswith("REAL COST")) - 1
    tot_rab = akhir + 1
    db = {}
    ws = wv["Database"]
    sebelum = None
    for r in range(1, 45):
        lb = _t(ws.cell(r, 2).value).upper()
        if not lb:
            continue
        key = next((k for l_, k in DB_LABEL if lb == l_), None)
        if lb == "DIREKTUR":
            key = "dirkontraktor" if sebelum == "kontraktor" else "dirkonsultan"
        if key and key not in db:
            db[key] = r
        if key in ("kontraktor", "konsultan"):
            sebelum = key
    # baris OPD (kepala dinas ...) di bawah konsultan: 3 baris teks tanpa nilai di kolom C
    opd = [r for r in range(26, 34) if _t(ws.cell(r, 2).value) and not _t(ws.cell(r, 3).value)]
    return {"rab_awal": awal, "rab_akhir": akhir, "rab_total": tot_rab, "pola": pola, "mc_off": off,
            "mc_akhir": mc_akhir, "db": db, "db_opd": opd[:3], "_wf": wf, "_wv": wv}


# ----------------------------------------------------------------- susun baris RAB baru
def _no(b, cadangan):
    """Nomor dari RAB masukan apa adanya (A., I, 1., ...); nomor buatan hanya bila sel nomor di RAB kosong."""
    no = " ".join(str(b.get("no") or "").split())
    return no or cadangan


def susun_baris(rab):
    """Baris blok RAB baru: [{jenis, no, uraian, sat, vol, harga, status, vol_ref, kuning}]. Susunan baris = RAB
    masukan persis: tiap baris kosong di RAB masukan jadi baris kosong juga (baris tersembunyi tidak ikut), tanpa
    baris 'Jumlah' per grup; ditutup 1 baris kosong sebelum REAL COST (MC-0 = cermin baris RAB tanpa baris itu)."""
    import baca_rab as br
    hasil, g, sg, n_item = [], 0, 0, 0
    grup_terbuka = False
    sembunyi = set(rab.get("r_tersembunyi") or ())
    r_lalu = None

    for b in rab["baris"]:
        j = b["jenis"]
        r = b.get("r")
        if r and r_lalu:  # baris kosong di antara dua baris RAB masukan
            n = sum(1 for x in range(r_lalu + 1, r) if x not in sembunyi)
            hasil += [{"jenis": "kosong"} for _ in range(min(n, 5))]
        r_lalu = r or r_lalu
        if j == "grup":
            g += 1
            sg, n_item = 0, 0
            hasil.append({"jenis": "grup", "no": _no(b, ROMAWI[g] if g < len(ROMAWI) else str(g)),
                          "uraian": b["uraian"], "r": b.get("r")})
            grup_terbuka = True
            continue
        if not grup_terbuka:
            g += 1
            hasil.append({"jenis": "grup", "no": ROMAWI[g], "uraian": "PEKERJAAN"})
            grup_terbuka = True
        if j == "subgrup":
            sg += 1
            n_item = 0
            hasil.append({"jenis": "subgrup", "no": _no(b, f"{ROMAWI[g]}.{sg}"), "uraian": b["uraian"],
                          "r": b.get("r")})
        elif j == "induk":
            n_item += 1
            hasil.append({"jenis": "induk", "no": _no(b, str(n_item)), "uraian": b["uraian"], "r": b.get("r")})
        elif j == "item":
            n_item += 1
            hasil.append(dict(b, jenis="item", no=_no(b, str(n_item)), kuning=br.perlu_peringatan(b)))
        elif j == "subitem":
            hasil.append(dict(b, jenis="subitem", no="-", kuning=br.perlu_peringatan(b)))
    hasil.append({"jenis": "kosong"})  # penutup sebelum REAL COST (tidak punya pasangan di MC-0)
    return hasil


def _geser(f, dari, ke):
    """Terjemahkan rumus pola dari baris `dari` ke baris `ke` (rujukan relatif ikut bergeser)."""
    if not (isinstance(f, str) and f.startswith("=")):
        return f
    try:
        return Translator(f, origin=f"A{dari}").translate_formula(f"A{ke}")
    except Exception:
        return f


# ----------------------------------------------------------------- isi template
def buat(rab, data, path_out, bagian=None, template=TEMPLATE, logo_opd=None, logo_konsultan=None,
         kop_kontraktor=None, tandai_kuning=True, mesin=None, log=print):
    """rab: hasil baca_rab.baca(); data: dict DATA_KOSONG; bagian: daftar kunci BAGIAN yang dibuat."""
    import kantor
    aktif = {k for k, _, _, a in BAGIAN if a}
    bagian = set(bagian or aktif) | WAJIB
    tidak_bisa = sorted(bagian - aktif)
    if tidak_bisa:
        log("  * belum tersedia di tahap ini (dilewati): " + ", ".join(tidak_bisa))
    bagian &= aktif
    P = pola_template(template)
    wf = P["_wf"]
    baris = susun_baris(rab)
    n_baru = len(baris)
    a0, a1 = P["rab_awal"], P["rab_akhir"]
    n_lama = a1 - a0 + 1
    d = n_baru - n_lama
    off = P["mc_off"]
    os.makedirs(os.path.dirname(os.path.abspath(path_out)) or ".", exist_ok=True)
    shutil.copy(template, path_out)
    import time
    t0 = time.time()
    k = kantor.buka(path_out, mesin)
    log(f"  mengisi template dengan {k.nama} ... ({time.time() - t0:.0f} dtk)")

    def tahap(nm):
        log(f"  - {nm} ({time.time() - t0:.0f} dtk)")
    try:
        sh_rab, sh_mc = "RAB ", "MC O"
        # 6. BACKUP MC-0
        ada_sumber = os.path.isfile(rab.get("path") or "")  # bangun ulang dari data proyek: sumber bisa hilang
        if "backup0" in bagian:
            if rab.get("backup") and ada_sumber:
                import tempfile
                import bersihkan_xlsx
                idx = k.sheets().index("BACKUP MC-0")
                nxt = k.sheets()[idx + 1]
                k.hapus_sheet("BACKUP MC-0")
                tmpd = tempfile.mkdtemp(prefix="rab_bersih_")
                salinan = os.path.join(tmpd, "rab.xlsx")
                bersihkan_xlsx.bersihkan(rab["path"], salinan)  # buang ribuan nama rusak & link file luar
                try:
                    k.impor_sheet(salinan, rab["backup"], "BACKUP MC-0", sebelum=nxt)
                finally:
                    shutil.rmtree(tmpd, ignore_errors=True)
            tahap("Backup MC-0 diimpor")
        # 1. salin pola baris ke sheet bantu
        k.tambah_sheet("_pola")
        urut = ["grup", "subgrup", "induk", "item", "subitem", "kosong", "jumlah"]
        pola_rab = {j: P["pola"].get(j, P["pola"]["item"]) for j in urut}
        for i, j in enumerate(urut):
            k.salin_baris(sh_rab, pola_rab[j], "_pola", i + 1)
            k.salin_baris(sh_mc, pola_rab[j] + off, "_pola", i + 21)
        tahap("pola baris disalin")
        # 2. ubah ukuran blok (sisip/hapus di DALAM blok supaya SUM total ikut melebar/menyempit)
        if d > 0:
            k.sisip_baris(sh_rab, a0 + 2, d)
            k.sisip_baris(sh_mc, a0 + off + 2, d)
        elif d < 0:
            k.hapus_baris(sh_rab, a0 + 2, -d)
            k.hapus_baris(sh_mc, a0 + off + 2, -d)
        tot_rab = P["rab_total"] + d
        tot_mc = P["mc_akhir"] + 1 + d
        tahap(f"ukuran blok diubah ({d:+d} baris)")
        # 3. tulis baris RAB & MC-0
        mc_f = wf["MC O"]
        grup_mulai = None
        for i, b in enumerate(baris):
            r = a0 + i
            j = b["jenis"]
            k.salin_baris("_pola", urut.index(j) + 1, sh_rab, r)
            isi = [None] * 11  # kolom B..L
            if j == "grup":
                grup_mulai = r + 1
                isi[0], isi[1] = b["no"], b["uraian"]
            elif j in ("subgrup", "induk"):
                isi[0], isi[1] = b["no"], b["uraian"]
            elif j in ("item", "subitem"):
                if j == "item":
                    isi[0], isi[1] = int(b["no"]) if str(b["no"]).isdigit() else b["no"], b["uraian"]
                else:
                    isi[1], isi[2] = "-", b["uraian"]
                isi[5] = b["sat"]
                if b.get("vol_ref") and b["vol_ref"][0] == rab.get("backup") and "backup0" in bagian:
                    isi[10] = f"='BACKUP MC-0'!{b['vol_ref'][1]}"
                else:
                    isi[10] = b["vol"] if b["vol"] is not None else 0
                isi[6] = f"=+ROUND(L{r},2)"
                isi[7] = b["harga"] if b["harga"] is not None else 0
                isi[8] = f"=H{r}*I{r}"
            elif j == "jumlah":
                isi[4] = "Jumlah "
                isi[8] = f"=SUM(J{grup_mulai}:J{r - 1})"
            k.tulis_baris(sh_rab, r, 2, isi)
            if tandai_kuning and b.get("kuning"):
                k.warnai(sh_rab, r, 2, 10, "FFF2CC")
            # MC-0 (cermin baris RAB; baris 'Jumlah' terakhir tidak punya pasangan)
            if i < n_baru - 1:
                rm = r + off
                k.salin_baris("_pola", urut.index(j) + 21, sh_mc, rm)
                pr = pola_rab[j] + off
                isi = []
                for c in range(2, 27):
                    f = mc_f.cell(pr, c).value
                    if isinstance(f, str) and f.startswith("="):
                        f = _tanpa_nol(re.sub(r"\$M\$\d+", f"$M${tot_mc}", _geser(f, pr, rm)))
                    isi.append(None if j == "jumlah" else f)
                if j in ("item", "subitem"):
                    isi[KOL_BOBOT - 2] = rumus_bobot(rm, a0 + off, tot_mc)
                k.tulis_baris(sh_mc, rm, 2, isi)
                if j in ("item", "subitem") and b.get("vol_mc0") is not None:
                    k.tulis(sh_mc, rm, 11, b["vol_mc0"])  # volume MC.O hasil ukur ulang (selain itu = kontrak)
                if j in ("item", "subitem"):
                    k.tulis(sh_mc, rm, KOL_SELISIH, f'=IF(N(U{rm})=0,"",ROUND(N(U{rm}),3)-N(U{rm})+ROW()*1E-12)')
                    k.tulis(sh_mc, rm, KOL_BULAT, f"=ROUND(N(U{rm}),3)")
        # bobot MC-0: total TEPAT 100,000 (selisih pembulatan dibagi +/-0,001 ke item yang paling dekat 0,0005)
        k.tulis(sh_mc, tot_mc, KOL_SELISIH, f"=ROUND((100-SUM(AB{a0 + off}:AB{tot_mc - 1}))*1000,0)")
        k.tulis(sh_mc, tot_mc, KOL_BOBOT, f"=ROUND(SUM(V{a0 + off}:V{tot_mc - 1}),3)")
        tahap("RAB & MC-0 ditulis")
        # format baris (tebal, rata/indent, tinggi baris, sembunyi) mengikuti RAB masukan
        kp = rab.get("kepala") or {}
        if kp.get("no") and kp.get("uraian") and ada_sumber:
            ur = tuple(dict.fromkeys([kp["uraian"]] + list(range(kp["no"] + 1, (kp.get("sat") or kp["uraian"] + 3)))))
            kol = [(kp["no"], 2), (ur, 3), (ur, 4)] + \
                  [(kp[x], c) for x, c in (("sat", 7), ("vol", 8), ("harga", 9), ("jumlah", 10)) if kp.get(x)]
            pas = [(a0 + i, b.get("r")) for i, b in enumerate(baris) if b.get("r")]
            celah = [a0 + i for i, b in enumerate(baris) if not b.get("r") and b["jenis"] == "kosong"]
            n_f = kantor.ikut_format(k, sh_rab, rab["path"], rab["sheet"], pas, kol, log, celah=celah)
            # MC-0: kolom MC.O (K..M), tambah / kurang (N..Q) & bobot (U, V) ikut format volume / harga / jumlah RAB
            # (TS mengambil volume dari K & bobot dari V, jadi formatnya turun sampai TS & Mingguan)
            kol_mc = kol + [(kp[x], c) for x, c in (("vol", 11), ("harga", 12), ("jumlah", 13), ("vol", 14),
                                                     ("jumlah", 15), ("vol", 16), ("jumlah", 17), ("jumlah", 21),
                                                     ("jumlah", 22)) if kp.get(x)]
            kantor.ikut_format(k, sh_mc, rab["path"], rab["sheet"], [(r + off, s_) for r, s_ in pas], kol_mc, log,
                               celah=[r + off for r in celah])
            tahap(f"format {n_f} baris mengikuti RAB masukan")
        # 4. total RAB: PPN & pagu. REAL COST = jumlah semua item (tanpa baris 'Jumlah' per grup -> tidak dibagi 2)
        k.tulis(sh_rab, tot_rab, 10, f"=SUM(J{a0}:J{tot_rab - 1})")
        ppn = rab.get("ppn") or 0.11
        k.tulis(sh_rab, tot_rab + 1, 6, f"PPN {round(ppn * 100):g}%")
        k.tulis(sh_rab, tot_rab + 1, 10, f"={ppn:g}*J{tot_rab}")
        k.tulis(sh_mc, tot_mc + 1, 6, f"PPN {round(ppn * 100):g}%")
        for col in ("J", "M", "O", "Q"):
            ci = openpyxl.utils.column_index_from_string(col)
            k.tulis(sh_mc, tot_mc + 1, ci, f"={ppn:g}*{col}{tot_mc}")
        kol_i = k.baca_blok(sh_rab, tot_rab, 9, tot_rab + 40, 9)
        r_pagu = None
        for i_, (v,) in enumerate(kol_i):
            if _t(v).upper() == "PAGU":  # pagu kosong = dikosongkan (bukan angka contoh template)
                k.tulis(sh_rab, tot_rab + i_, 10, f'=IF({DB_PAGU}="","",{DB_PAGU})')  # link ke Database
                r_pagu = tot_rab + i_
            elif _t(v).upper() == "SISA" and r_pagu:
                f = k.rumus(sh_rab, tot_rab + i_, 10) or ""
                if f.startswith("=") and "IF(" not in f.upper():  # tanpa pagu: sisa kosong, bukan minus nilai RAB
                    k.tulis(sh_rab, tot_rab + i_, 10, f'=IF(J{r_pagu}="","",{f[1:]})')
                break
        # kop RAB
        kop = {"KEGIATAN": "kegiatan", "SUB KEGIATAN": "subkegiatan", "PEKERJAAN": "pekerjaan", "LOKASI": "lokasi",
               "TAHUN ANGGARAN": "tahun"}
        kop_blok = k.baca_blok(sh_rab, 1, 2, a0 - 1, 2)
        for rr in range(1, a0):
            lb = _t(kop_blok[rr - 1][0]).upper()
            if lb in kop:  # link ke Database (kosong di Database = kosong di sini)
                k.tulis(sh_rab, rr, 6, f"=UPPER({db_ref(kop[lb], P)})")
                if lb == "PEKERJAAN":
                    k.tulis(sh_rab, rr + 1, 6, None)
        # 5. Database
        isi_database(k, P, data)
        tahap("Database")
        if "backup0" in bagian and not rab.get("backup"):
            _backup_sederhana(k, baris, a0)
        tahap("Backup MC-0")
        # 7. COVER
        if "cover" in bagian:  # sheet COVER: hanya sampul laporan yang dibuat (bertumpuk bila digabung)
            import sampul
            sampul.bangun(k, [{"jenis": "mc0"}] if "mc0" in bagian else [{"jenis": "fisik"}], data,
                          logo_opd, logo_konsultan, kop_kontraktor, log)
        tahap("COVER")
        for s_ in ("RAB ", "MC O"):
            if s_ in k.sheets():
                k.muat_lebar(s_)
        # 8. buang sheet yang tidak dibuat
        k.hapus_sheet("_pola")
        buang = [s for kk, _, ss, _ in BAGIAN if kk not in bagian for s in ss]
        for s in buang:
            if s in k.sheets():
                k.hapus_sheet(s)
        tahap("menyimpan")
        k.simpan(path_out)
    finally:
        k.tutup()
    log(f"Selesai: {path_out}")
    return path_out


def _rupiah(v):
    """'179.381.400' / '179381400,50' / 179381400 -> float; kosong/tak terbaca -> None."""
    if v in (None, ""):
        return None
    if isinstance(v, (int, float)):
        return float(v) or None
    t = re.sub(r"[^\d,.]", "", str(v))
    if not t:
        return None
    if "," in t:
        t = t.replace(".", "").replace(",", ".")
    elif t.count(".") > 1 or re.search(r"\.\d{3}$", t):
        t = t.replace(".", "")
    try:
        return float(t) or None
    except ValueError:
        return None


def _tgl(s):
    import buat_laporan as bl
    import jadwal as jd
    t = jd.ke_tanggal(s[:10] if isinstance(s, str) and re.match(r"\d{4}-\d{2}-\d{2}", s) else s) or \
        bl.parse_tgl(s)
    return dt.datetime(t.year, t.month, t.day) if t else None


# ----------------------------------------------------------------- data kontrak dari file Excel lain
ALIAS_KONTRAK = {
    "kegiatan": ("KEGIATAN", "NAMA KEGIATAN", "PROGRAM KEGIATAN"),
    "subkegiatan": ("SUB KEGIATAN", "SUB-KEGIATAN", "SUBKEGIATAN", "NAMA SUB KEGIATAN"),
    "pekerjaan": ("PEKERJAAN", "NAMA PEKERJAAN", "PAKET PEKERJAAN", "NAMA PAKET", "PAKET"),
    "lokasi": ("LOKASI", "LOKASI PEKERJAAN"),
    "nospk": ("NO. SPK", "NO SPK", "NOMOR SPK", "NO. KONTRAK", "NO KONTRAK", "NOMOR KONTRAK", "NOMOR SURAT PERJANJIAN"),
    "tglspk": ("TANGGAL SPK", "TGL SPK", "TGL. SPK", "TANGGAL KONTRAK", "TGL KONTRAK", "TGL. KONTRAK"),
    "nilaispk": ("NILAI SPK", "NILAI KONTRAK", "NILAI PEKERJAAN"),
    "nospmk": ("NO. SPMK", "NO SPMK", "NOMOR SPMK"),
    "tglspmk": ("TANGGAL SPMK", "TGL SPMK", "TGL. SPMK", "TANGGAL MULAI", "TANGGAL MULAI KERJA"),
    "waktu": ("WAKTU PELAKSANAAN", "JANGKA WAKTU", "JANGKA WAKTU PELAKSANAAN", "MASA PELAKSANAAN"),
    "tahun": ("TAHUN ANGGARAN", "TA", "T.A."),
    "pagu": ("PAGU", "PAGU ANGGARAN", "NILAI PAGU", "HPS"),
    "satker": ("SATKER", "SATUAN KERJA", "SATUAN KERJA / DINAS", "SATUAN KERJA PERANGKAT DAERAH", "SKPD", "NAMA SKPD"),
    "kontraktor": ("PENYEDIA/ KONTRAKTOR", "PENYEDIA/KONTRAKTOR", "PENYEDIA", "KONTRAKTOR", "PENYEDIA JASA",
                   "KONTRAKTOR PELAKSANA"),
    "dirkontraktor": ("DIREKTUR KONTRAKTOR", "DIREKTUR PENYEDIA"),
    "pelaksana": ("PELAKSANA", "PELAKSANA LAPANGAN", "SITE MANAGER"),
    "k3": ("K3", "PETUGAS K3", "AHLI K3", "PETUGAS KESELAMATAN KONSTRUKSI"),
    "konsultan": ("KONSULTAN PENGAWAS", "KONSULTAN", "PENGAWAS"),
    "dirkonsultan": ("DIREKTUR KONSULTAN",),
    "teamleader": ("TEAM LEADER", "TEAM LEADER PENGAWAS"),
    "inspector": ("INSPECTOR", "INSPEKTOR", "PENGAWAS LAPANGAN"),
    "ppk": ("PPK", "PEJABAT PEMBUAT KOMITMEN", "NAMA PPK"),
    "nipppk": ("NIP PPK", "NIP. PPK"),
    "pptk": ("PPTK", "PEJABAT PELAKSANA TEKNIS KEGIATAN", "NAMA PPTK"),
    "nippptk": ("NIP PPTK", "NIP. PPTK"),
}


def _label(v):
    t = " ".join(str(v or "").split()).upper().rstrip(":").strip()
    return re.sub(r"^\d+[.)]\s*", "", t)  # "1. Nama Pekerjaan" -> NAMA PEKERJAAN


def _sah(key, v):
    """Buang isi kosong/semu: 0 dan jam 00:00 (rumus rujukan ke sel kosong), waktu/tanggal tanpa angka."""
    if v in (None, "") or isinstance(v, dt.time) or (isinstance(v, (int, float)) and not v):
        return False
    if key in ("waktu", "tglspk", "tglspmk", "tahun", "nilaispk", "pagu") and isinstance(v, str):
        if not re.search(r"\d", v):
            return False
    if key in ("tglspk", "tglspmk"):  # tanggal serial 0 (30 Desember 1899) = sel kosong
        t = v if isinstance(v, (dt.date, dt.datetime)) else None
        if t is None:
            m = re.search(r"(18|19|20)\d\d", str(v))
            return bool(m) and int(m.group(0)) >= 1950
        return t.year >= 1950
    if isinstance(v, (int, float)) and key not in ("nilaispk", "pagu", "waktu", "tahun", "nospk", "nospmk",
                                                   "nipppk", "nippptk"):
        return False  # nama/teks berisi angka saja: nomor urut kolom, bukan isian
    return True


def baca_data_kontrak(path):
    """Data kontrak dari file Excel: sheet Database (template laporan fisik) dulu, lalu semua sheet dicari
    pasangan label : isi (isi = sel tak kosong pertama di kanan label, selain ':')."""
    import jadwal as jd
    data = {k: v for k, v in jd.data_database(path).items() if _sah(k, v)}
    cari = {}
    for key, als in ALIAS_KONTRAK.items():
        for a in als:
            cari.setdefault(a, key)
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    for ws in wb.worksheets:
        sebelum = None
        for row in ws.iter_rows(max_row=300, max_col=30, values_only=True):
            for j, sel in enumerate(row):
                if not isinstance(sel, str):
                    continue
                lb = _label(sel)
                key = cari.get(lb)
                if lb in ("DIREKTUR", "NAMA DIREKTUR"):
                    key = {"kontraktor": "dirkontraktor", "konsultan": "dirkonsultan"}.get(sebelum)
                elif lb in ("NIP", "NIP."):
                    key = {"ppk": "nipppk", "pptk": "nippptk"}.get(sebelum)
                if not key:
                    continue
                if key in ("kontraktor", "konsultan", "ppk", "pptk"):
                    sebelum = key
                isi = next((x for x in row[j + 1:j + 6] if x not in (None, "") and str(x).strip() not in (":", "=")),
                           None)
                if isinstance(isi, str):
                    isi = isi.strip().lstrip(":").strip()
                if _sah(key, isi) and key not in data and not (isinstance(isi, str) and cari.get(_label(isi))):
                    data[key] = isi
                break  # satu label per baris
    wb.close()
    return data


def teks_kontrak(key, v):
    """Nilai sel -> teks isian form (tanggal '05 Juni 2026', rupiah '1.234.567', hari bilangan bulat)."""
    import buat_laporan as bl
    if isinstance(v, (dt.datetime, dt.date)):
        return bl.tgl_id(v.date() if isinstance(v, dt.datetime) else v)
    if isinstance(v, (int, float)):
        if key in ("nilaispk", "pagu"):
            bulat = round(v)
            return f"{bulat:,}".replace(",", ".") if abs(v - bulat) < 0.005 else \
                f"{v:,.2f}".replace(",", "#").replace(".", ",").replace("#", ".")
        if float(v).is_integer():
            return str(int(v))
    return " ".join(str(v).split())


def isi_database(k, P, data):
    """Tulis data kontrak (form) ke sheet Database template. Isian kosong tetap kosong (ditulis ="" supaya sel
    yang merujuknya juga kosong, bukan 0 / teks contoh template)."""
    for key, rr in P["db"].items():
        v = data.get(key)
        if isinstance(v, str):
            v = v.strip()
        if key in ("tglspk", "tglspmk") and isinstance(v, str) and v:
            v = _tgl(v) or v
        if key == "nilaispk":
            v = _rupiah(v) if v not in (None, "") else None
        if key == "waktu" and isinstance(v, str) and v:
            m = re.match(r"\d+", v)
            v = int(m.group(0)) if m else v
        k.tulis("Database", rr, 3, v if v not in (None, "") else '=""')
    for rr, key in zip(P["db_opd"] or [29, 30, 31], ("opd1", "opd2", "opd3")):
        k.tulis("Database", rr, 2, (data.get(key) or "").strip() or '=""')
    # data kontrak tambahan (kop dinas, pagu) di blok E:F, di samping data kontrak
    for i, (lb, key) in enumerate(DB_TAMBAHAN):
        v = data.get(key)
        v = _rupiah(v) if key == "pagu" else (" ".join(str(v).split()) if v not in (None, "") else None)
        k.tulis("Database", 2 + i, 5, lb)
        k.tulis("Database", 2 + i, 6, v if v not in (None, "") else '=""')
    import jadwal as jd
    n = len(jd.minggu_kalender(jd.ke_tanggal(data.get("tglspk")), _int(data.get("waktu")))) if \
        jd.ke_tanggal(data.get("tglspk")) and _int(data.get("waktu")) else 0
    rumus_periode(k, n_minggu=n)


def rumus_periode(k, sh="Database", n_minggu=0):
    """Tabel minggu & bulan di Database: minggu 1 = tanggal SPK s/d hari Minggu pertama, minggu berikutnya
    Senin-Minggu, minggu terakhir s/d akhir kontrak (tgl SPK + waktu pelaksanaan - 1); bulan = 4 minggu."""
    kolB = [(_t(v).upper() if v is not None else "") for (v,) in k.baca_blok(sh, 40, 2, 80, 2)]
    try:
        m0 = 40 + next(i for i, t in enumerate(kolB) if t in ("MINNGU", "MINGGU"))
        b0 = 40 + next(i for i, t in enumerate(kolB) if t == "BULAN")
    except StopIteration:
        return
    akhir = "$C$7+VALUE($C$14)-1"
    w1, w2 = m0 + 1, b0 - 2          # baris minggu I .. terakhir (b0-1 = baris jumlah hari)
    n_bln_tpl = 4
    if n_minggu > w2 - w1 + 1:       # proyek lebih panjang dari tabel: tambah baris minggu (baris lain ikut turun)
        tambah = n_minggu - (w2 - w1 + 1)
        k.sisip_baris(sh, w2 + 1, tambah)
        for i in range(tambah):
            k.salin_baris(sh, w2, sh, w2 + 1 + i)
        w2 += tambah
        b0 += tambah
    for i, r in enumerate(range(w1, w2 + 1), 1):
        k.tulis_baris(sh, r, 2, [_romawi(i), _kata(i)])
    n_bln = -(-max(n_minggu, w2 - w1 + 1) // 4)
    if n_bln > n_bln_tpl:
        r_akhir = b0 + n_bln_tpl
        for i in range(n_bln - n_bln_tpl):
            k.salin_baris(sh, r_akhir, sh, r_akhir + 1 + i)
    for i in range(1, max(n_bln, n_bln_tpl) + 1):
        k.tulis_baris(sh, b0 + i, 2, [_romawi(i), _kata(i)])
    tot = b0 - 1
    for r in range(w1, w2 + 1):
        if r == w1:
            d = '=IF(OR($C$7="",$C$14=""),"",$C$7)'
            e = f'=IF(D{r}="","",MIN(D{r}+7-WEEKDAY(D{r},2),{akhir}))'
        else:
            d = f'=IF(E{r - 1}="","",IF(E{r - 1}>={akhir},"",E{r - 1}+1))'
            e = f'=IF(D{r}="","",MIN(D{r}+6,{akhir}))'
        k.tulis_baris(sh, r, 4, [d, e, f'=IF(D{r}="","",D{r})', f'=IF(E{r}="","",E{r})',
                                 f'=IF(D{r}="","",E{r}-D{r}+1)', f'=IF(D{r}="","",SUM($H${w1}:H{r}))',
                                 f'=IF(D{r}="","",$H${tot}-I{r})'])
    k.tulis(sh, tot, 8, f"=SUM(H{w1}:H{w2})")
    bl1 = b0 + 1
    for i_, r in enumerate(range(bl1, bl1 + max(n_bln, n_bln_tpl))):
        a = w1 + 4 * i_
        if a > w2:
            break
        z = min(a + 3, w2)
        k.tulis_baris(sh, r, 4, [f'=IF(D{a}="","",D{a})', f'=IF(D{r}="","",MAX(E{a}:E{z}))',
                                 f'=IF(D{r}="","",D{r})', f'=IF(E{r}="","",E{r})',
                                 f'=IF(D{r}="","",E{r}-D{r}+1)', f'=IF(D{r}="","",SUM($H${bl1}:H{r}))',
                                 f'=IF(D{r}="","",$H${tot}-I{r})'])


def tata_db(k, sh="Database"):
    """Letak tabel di Database: {'minggu': baris minggu I, 'bulan': baris bulan I, 'n_minggu', 'n_bulan'}."""
    kolB = [(_t(v).upper() if v is not None else "") for (v,) in k.baca_blok(sh, 40, 2, 260, 2)]
    try:
        m0 = next(i for i, t in enumerate(kolB) if t in ("MINNGU", "MINGGU"))
        b0 = next(i for i, t in enumerate(kolB) if t == "BULAN")
    except StopIteration:
        return None
    nb = 0
    while b0 + 1 + nb < len(kolB) and kolB[b0 + 1 + nb]:
        nb += 1
    return {"minggu": 41 + m0, "bulan": 41 + b0, "n_minggu": b0 - m0 - 2, "n_bulan": nb}


# ----------------------------------------------------------------- rumus link antar-sheet (data di depannya)
_REF = r"(?:'[^']+'!|[A-Za-z_]\w*!)?\$?[A-Z]{1,3}\$?\d+"


def _tanpa_nol(f):
    """Rumus baris MC-0 template -> tanpa tampilan 0: link ke sel lain = link() (kosong/0 -> spasi), perkalian 2 sel
    = kali(), IF(...,0) -> IF(...," "), rumus hitung lain dibungkus IFERROR(...," ")."""
    m = re.fullmatch(r"=\+?(" + _REF + r")", f)
    if m:
        return link(m.group(1))
    m = re.fullmatch(r"=\+?(" + _REF + r")\*(" + _REF + r")", f)
    if m:
        return kali(m.group(1), m.group(2))
    if re.fullmatch(r"=IF\(.*,0\)", f):
        return f[:-3] + ',\" \")'.replace("\\", "")
    if re.search(r"[-+*/]|ROUND\(", f[2:] if f.startswith("=+") else f[1:]):
        return '=IFERROR(' + f[1:].lstrip("+") + ',\" \")'.replace("\\", "")
    return f



def sel(sheet, kol, r):
    """Rujukan sel di sheet lain: 'MC O'!C20 (kol = nomor kolom atau huruf)."""
    huruf = kol if isinstance(kol, str) else openpyxl.utils.get_column_letter(kol)
    return "'" + sheet.replace("'", "''") + f"'!{huruf}{r}"


def link(ref):
    """Rumus link ke sel lain; sel sumber kosong / 0 tampil spasi (" "), bukan 0."""
    return f'=IF(OR({ref}="",{ref}=0)," ",{ref})'


def kali(a, b):
    """Rumus perkalian (mis. volume x harga satuan); hasil 0 / isian kosong tampil spasi (" ")."""
    return f'=IF(N({a})*N({b})=0," ",{a}*{b})'


def periode_db(data):
    """Periode yang dihitung rumus tabel Database (untuk dicocokkan sebelum me-link): {'minggu': [(awal, akhir)],
    'bulan': [(awal, akhir)]} — minggu dari tanggal SPK s/d Minggu, bulan = 4 minggu."""
    import jadwal as jd
    mg = jd.minggu_kalender(jd.ke_tanggal(data.get("tglspk")), _int(data.get("waktu"))) \
        if jd.ke_tanggal(data.get("tglspk")) and _int(data.get("waktu")) else []
    mg = [(a, b) for _, a, b in mg]
    bl = [(mg[i][0], mg[min(i + 3, len(mg) - 1)][1]) for i in range(0, len(mg), 4)]
    return {"minggu": mg, "bulan": bl}


def link_periode(tata, data, jenis, n, awal, akhir):
    """(rujukan awal, rujukan akhir) ke tabel Database bila periode ke-n di Database sama dengan awal/akhir;
    selain itu None (mis. minggu sesudah addendum yang melewati waktu pelaksanaan awal)."""
    import jadwal as jd
    per = periode_db(data).get(jenis, [])
    a, b = jd.ke_tanggal(awal), jd.ke_tanggal(akhir)
    if not tata or not (1 <= n <= len(per)) or per[n - 1] != (a, b):
        return None
    ra, rb = ref_periode(tata, jenis, n, "D"), ref_periode(tata, jenis, n, "E")
    return (ra, rb) if ra and rb else None


def rumus_tgl(ref, besar=False):
    """Rumus teks tanggal Indonesia dari sel tanggal: '20 November 2026' (besar=True: huruf besar)."""
    t = f'TEXT({ref},"[$-421]dd mmmm yyyy")'
    return f'IF({ref}="","",{"UPPER(" + t + ")" if besar else t})'


def ref_periode(tata, jenis, n, kolom):
    """Rujukan sel tanggal awal ('D') / akhir ('E') minggu/bulan ke-n di tabel Database, atau None."""
    if not tata or n < 1 or n > tata["n_" + jenis]:
        return None
    return f"Database!${kolom}${tata[jenis] + n - 1}"


DB_TAMBAHAN = (("KOP PEMERINTAH", "pemda"), ("KOP DINAS 1", "dinas1"), ("KOP DINAS 2", "dinas2"),
               ("KOP ALAMAT", "alamat"), ("PAGU", "pagu"), ("SATKER", "satker"))
DB_PAGU = "Database!$F$6"
# kunci data -> sel Database (untuk rumus link); nama range template dipakai bila ada
NAMA_DB = {"kegiatan": "kegiatan", "subkegiatan": "subkegiatan", "pekerjaan": "pekerjaan", "lokasi": "lokasi",
           "nospk": "nospk", "tglspk": "tglspak", "nilaispk": "nilaispk", "nospmk": "nospmk", "tglspmk": "tglspmk",
           "waktu": "waktupel", "tahun": "tahun", "kontraktor": "kontraktor", "dirkontraktor": "dirkontraktor",
           "pelaksana": "pelaksana", "k3": "petugask3", "konsultan": "konsultan", "dirkonsultan": "dirkonsultan",
           "teamleader": "teamleader", "inspector": "inspector", "ppk": "ppk", "nipppk": "nipppk", "pptk": "pptk",
           "nippptk": "nippptk", "pemda": "Database!$F$2", "dinas1": "Database!$F$3", "dinas2": "Database!$F$4",
           "alamat": "Database!$F$5", "pagu": DB_PAGU, "satker": "Database!$F$7"}


def db_ref(key, P=None):
    """Rujukan rumus ke isian Database untuk kunci data (nama range template, mis. 'pekerjaan')."""
    return NAMA_DB[key]


def _int(v):
    try:
        return int(float(str(v).split()[0]))
    except (TypeError, ValueError, IndexError):
        return 0


_KATA = ["", "Satu", "Dua", "Tiga", "Empat", "Lima", "Enam", "Tujuh", "Delapan", "Sembilan", "Sepuluh", "Sebelas"]


def _kata(n):
    if n < len(_KATA):
        return _KATA[n]
    if n < 20:
        return _KATA[n - 10] + " Belas"
    puluh, sisa = divmod(n, 10)
    return (_KATA[puluh] + " Puluh" + (" " + _KATA[sisa] if sisa else "")) if puluh < 10 else str(n)


def _romawi(n):
    hasil = ""
    for v, r in ((1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"), (50, "L"), (40, "XL"),
                 (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")):
        while n >= v:
            hasil += r
            n -= v
    return hasil


def _backup_sederhana(k, baris, a0):
    """Tanpa sheet backup di file RAB: BACKUP MC-0 berisi daftar volume (uraian, volume, satuan)."""
    sh = "BACKUP MC-0"
    k.kosongkan(sh, 9, 2, 480, 32)
    r = 9
    for i, b in enumerate(baris):
        if b["jenis"] in ("grup", "subgrup", "induk"):
            k.tulis(sh, r, 2, b["no"])
            k.tulis(sh, r, 3, b["uraian"])
        elif b["jenis"] in ("item", "subitem"):
            k.tulis(sh, r, 2, b["no"] if b["jenis"] == "item" else "-")
            k.tulis(sh, r, 3, b["uraian"])
            k.tulis(sh, r, 28, b["vol"] or 0)
            k.tulis(sh, r, 29, b["sat"])
            k.tulis("RAB ", a0 + i, 12, f"='BACKUP MC-0'!AB{r}")
        else:
            continue
        r += 1


def _rasio(path):
    try:
        from PIL import Image
        with Image.open(path) as im:
            return im.width / max(im.height, 1)
    except Exception:
        return None


# ----------------------------------------------------------------- CLI
def main():
    import argparse
    import baca_rab as br
    ap = argparse.ArgumentParser(description="Laporan fisik lengkap dari template (tahap 1: dari RAB)")
    ap.add_argument("--rab", default="")
    ap.add_argument("--rab-json", default="", help="RAB hasil scan tersimpan di data proyek (pengganti --rab)")
    ap.add_argument("--sheet", default="", help="nama sheet RAB (kosong = cari otomatis)")
    ap.add_argument("--kelompok", type=int, default=0,
                    help="kelompok harga ke-n bila sheet punya beberapa (HPS/penawaran/nego); 0 = paling kanan")
    ap.add_argument("--output", required=True)
    ap.add_argument("--data", default="", help="JSON data kontrak (kunci seperti DATA_KOSONG)")
    ap.add_argument("--bagian", default="", help="kunci dipisah koma: " + ",".join(k for k, *_ in BAGIAN))
    ap.add_argument("--analisa", default="", help="workbook AHSP Cipta Karya bila RAB tanpa sheet analisa")
    ap.add_argument("--kop-dinas", "--logo-opd", dest="logo_opd", default="", help="gambar kop dinas (cover)")
    ap.add_argument("--kop-pengawas", "--logo-konsultan", dest="logo_konsultan", default="",
                    help="gambar kop konsultan pengawas (cover)")
    ap.add_argument("--kop-kontraktor", default="")
    ap.add_argument("--tanpa-kuning", action="store_true")
    ap.add_argument("--gabung-ke", default="", help="tambahkan sheet hasil ke workbook ini (dicadangkan dulu)")
    ap.add_argument("--mesin", default="", choices=["", "excel", "libre"])
    ap.add_argument("--cek-saja", action="store_true", help="hanya scan RAB (laporan CEK RAB)")
    ap.add_argument("--ubah", default="", help="JSON isian RAB yang diubah di app: {baris: {no, uraian, sat, vol, "
                                               "harga}}")
    a = ap.parse_args()
    data_ahsp = None
    if a.rab_json:  # bangun ulang dari data proyek: RAB sudah lengkap (status analisa ikut tersimpan)
        with open(a.rab_json, encoding="utf-8") as f:
            rab = json.load(f)
        for b in rab["baris"]:
            if isinstance(b.get("vol_ref"), list):
                b["vol_ref"] = tuple(b["vol_ref"])
    elif not a.rab:
        raise SystemExit("Isi --rab atau --rab-json.")
    else:
        rab = br.baca(a.rab, sheet=a.sheet or None, kelompok=a.kelompok - 1 if a.kelompok else None,
                      ikut_sembunyi=True)
    if not rab["ada_sheet_analisa"] and not a.rab_json:
        import ahsp_ck as ck
        data_ahsp = ck.muat(a.analisa) if a.analisa and os.path.exists(a.analisa) else \
            ck.muat(os.path.join(SKILL_DIR, "template", "ahsp_ck_2025.json"))
        rab = br.baca(a.rab, data_ahsp, sheet=a.sheet or None,
                      kelompok=a.kelompok - 1 if a.kelompok else None, ikut_sembunyi=True)
    if a.analisa and os.path.exists(a.analisa) and not a.rab_json:  # file analisa = RAB perencanaan: pasangkan item -> analisanya
        import analisa_sheet as an
        an.hubungkan_perencanaan(rab, a.analisa)
    if a.ubah and os.path.exists(a.ubah):  # isian yang diubah di tabel scan app (file RAB asli tidak diubah)
        with open(a.ubah, encoding="utf-8") as f:
            ubah = {int(r): x for r, x in json.load(f).items()}
        n_u = 0
        for b in rab["baris"]:
            if b.get("r") in ubah:
                b.update({kk: v for kk, v in ubah[b["r"]].items() if kk in ("no", "uraian", "sat", "vol", "harga")})
                if b.get("vol") is not None and b.get("harga") is not None:
                    b["jumlah"] = b["vol"] * b["harga"]
                b["vol_ref"] = None  # volume diketik di app: bukan rujukan BACKUP MC-0
                n_u += 1
        print(f"  {n_u} baris RAB memakai isian yang diubah di app")
    n, hit, kuning = br.ringkas(rab)
    print(f"RAB '{rab['sheet']}': {n} item; " + ", ".join(f"{k} {v}" for k, v in sorted(hit.items())))
    for b in kuning:
        print(f"  ! KUNING baris {b['r']}: {b['uraian'][:60]} — {b['ket']}")
    import kantor
    kantor.cek_folder_tulis(a.output)
    if a.cek_saja:  # hanya scan: daftar item ke file '<output> - CEK RAB.xlsx'
        cek = os.path.splitext(a.output)[0] + " - CEK RAB.xlsx"
        br.tulis_laporan(rab, cek)
        print(f"Selesai: {cek}")
        return
    # generate MC-0: tanpa file CEK RAB (item kuning tetap ditandai di sheet RAB / MC-0 dan dicetak di log)
    data = dict(DATA_KOSONG)
    for kk, v in rab["info"].items():
        data[kk] = v
    if a.data:
        with open(a.data, encoding="utf-8") as f:
            data.update({kk: v for kk, v in json.load(f).items() if v not in (None, "")})
    bagian = [x.strip() for x in a.bagian.split(",") if x.strip()] or None
    buat(rab, data, a.output, bagian, logo_opd=a.logo_opd or None, logo_konsultan=a.logo_konsultan or None,
         kop_kontraktor=a.kop_kontraktor or None, tandai_kuning=not a.tanpa_kuning, mesin=a.mesin or None)
    if a.gabung_ke:
        import kantor
        sheets = openpyxl.load_workbook(a.output, read_only=True).sheetnames
        kantor.gabung_ke(a.gabung_ke, a.output, sheets, a.mesin or None, sampul=__import__("sampul").TERAKHIR)
        os.remove(a.output)
        print(f"Selesai: {a.gabung_ke}")


if __name__ == "__main__":
    main()
