#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Kebutuhan bahan & upah per minggu dari Laporan Mingguan (volume item x koefisien analisa), jadwal DROP bahan
(stok) dan sheet 'Breakdown Analisa' — dipakai Laporan Harian.

Aturan drop bahan:
  - kebutuhan tiap minggu dihitung dalam satuan beli (semen kg -> sak 50 kg, pasir/split/kerikil kg -> m3, ...)
  - STOK: bahan didrop hanya bila stok tidak cukup untuk kebutuhan minggu itu; jumlah drop dibulatkan ke atas ke
    kelipatan satuan kirim — pasir, koral/split/kerikil, batu: 1 truk = 8 m3; bahan lain: 1 satuan beli (sak,
    batang, lembar, kg, ...). Sisa jadi stok minggu berikutnya.
  - pasir / batu: bila SISA kebutuhan sampai akhir proyek < 8 m3, cukup sekali drop sejumlah sisa itu dibulatkan naik
    ke m3 utuh berikutnya (0,33 -> 1 m3; 3 -> 4 m3; 7,2 -> 8 m3), tidak 1 truk penuh.
  - tanggal drop = H-1 sebelum hari pertama bahan itu dipakai di minggu itu, mundur bila jatuh hari Minggu / libur.
"""
import math
import re

TRUK_M3 = 8.0
BERAT_ISI = {"pasir": 1400.0, "split": 1350.0, "kerikil": 1350.0, "koral": 1350.0, "batu pecah": 1350.0,
             "sirtu": 1500.0}
RE_CURAH = re.compile(r"pasir|split|kerikil|koral|batu|sirtu|tanah urug|urugan", re.I)
UNIT_BULAT = ("sak", "zak", "btg", "batang", "lbr", "lembar", "buah", "bh", "biji", "set", "roll", "unit", "pcs",
              "dus", "pail", "kaleng", "titik", "keping", "kg", "liter", "ltr", "m2", "m1", "m'", "m")


def _t(v):
    return " ".join(str(v).split()) if v is not None else ""


# Satuan beli di lapangan (ukuran standar pasar Indonesia; sumber: katalog / toko bahan, lihat CHANGELOG):
#   (pola nama, satuan analisa, satuan beli, isi per satuan beli)
SATUAN_BELI = (
    (r"baja ringan|kanal c|\bc\s?75|\breng\b|truss", ("m", "m'", "m1"), "batang (6 m)", 6.0),
    (r"kalsiplank|kalsi plank|lis ?plank|list ?plank|plank (fiber|semen|grc)|cement plank|silicate plank",
     ("m", "m'", "m1"), "lembar (3 m)", 3.0),
    (r"kalsiplank|kalsi plank|lis ?plank|list ?plank|cement plank|silicate plank", ("m2",), "lembar (0,2 x 3 m)", 0.6),
    (r"hollow", ("m", "m'", "m1"), "batang (6 m)", 6.0),
    (r"pipa.*(pvc|upvc)|(pvc|upvc).*pipa|pipa aw|pipa d\b", ("m", "m'", "m1"), "batang (4 m)", 4.0),
    (r"gypsum|gipsum", ("m2",), "lembar (1,2 x 2,4 m)", 2.88),
    (r"multiplek|multipleks|triplek|plywood", ("m2",), "lembar (1,22 x 2,44 m)", 2.9768),
    (r"kabel", ("m", "m'", "m1"), "roll (50 m)", 50.0),
    (r"cat (dasar|penutup|tembok|dinding|plafond|kayu|besi)|cat tembok|cat kayu|cat besi", ("kg",), "galon (5 kg)",
     5.0),
)
# keramik / granit per dus (isi keping per dus menurut ukuran; 30x30 & lain = perkiraan, cek di toko)
KERAMIK_DUS = {(20, 20): 25, (25, 25): 16, (30, 30): 11, (40, 40): 6, (50, 50): 4, (60, 60): 4, (20, 25): 20,
               (25, 40): 10, (30, 60): 6}
BATA_RINGAN_TEBAL = {"7,5": 0.075, "7.5": 0.075, "10": 0.10, "12,5": 0.125, "15": 0.15, "20": 0.20}


def _besi_batang(nl):
    """Berat 1 batang besi beton 12 m (kg) dari diameter di nama ('D10', 'Ø 12', 'diameter 8 mm'), atau None
    (diameter rentang seperti 'diameter < 12 mm' = tidak pasti -> tetap kg)."""
    if re.search(r"[<>≤≥]\s*\d|\d\s*-\s*\d", nl):
        return None
    m = re.search(r"(?:\bd|ø|φ|diameter|dia\.?)\s*(\d{1,2})\b(?!\s*[-x])", nl) or re.search(r"\b(\d{1,2})\s*mm\b", nl)
    if not m or not 6 <= int(m.group(1)) <= 32:
        return None
    return 0.006165 * int(m.group(1)) ** 2 * 12  # kg/m = 0,006165 x d^2 (SNI 2052)


def konversi(nama, sat, jml):
    """Bahan analisa -> (nama, satuan beli, jumlah TANPA pembulatan, satuan kirim) atau None (air: tidak dicatat)."""
    n = _t(nama)
    nl, s = n.lower(), _t(sat).lower()
    if nl == "air" or nl.startswith("air ") or (s in ("liter", "ltr", "l") and "air" in nl.split()):
        return None
    for pola, dari, ke, isi in SATUAN_BELI:
        if s in dari and re.search(pola, nl):
            return n, ke, jml / isi, 1.0
    if re.search(r"besi beton|baja tulangan|bjtp|bjts|tulangan", nl) and s == "kg":
        kg = _besi_batang(nl)
        if kg:
            return n, f"batang (12 m, {kg:.2f} kg)", jml / kg, 1.0
    if re.search(r"keramik|granit|homogeneous", nl) and s in ("buah", "bh", "keping", "m2"):
        m = re.search(r"(\d{2})\s*x\s*(\d{2})", nl)
        if m:
            a_, b_ = sorted((int(m.group(1)), int(m.group(2))))
            pcs = KERAMIK_DUS.get((a_, b_))
            if pcs:
                per_dus = pcs if s in ("buah", "bh", "keping") else pcs * a_ * b_ / 10000.0
                return n, f"dus (isi {pcs})", jml / per_dus, 1.0
    if re.search(r"bata ringan|hebel|celcon|aac", nl) and s in ("buah", "bh"):
        m = re.search(r"tebal\s*(\d+(?:[.,]\d)?)", nl)
        t = BATA_RINGAN_TEBAL.get(m.group(1)) if m else None
        if t:
            return n, "m3", jml * 0.6 * 0.2 * t, 1.0  # ukuran 60 x 20 cm (10 cm: 83 buah / m3)
    if ("semen" in nl or re.search(r"\bpc\b", nl)) and "warna" not in nl and s == "kg":
        return n, "sak", jml / 50.0, 1.0
    for kunci, bi in BERAT_ISI.items():
        if kunci in nl and s == "kg":
            return n, "m3", jml / bi, TRUK_M3
    if s == "m3":
        return n, "m3", jml, (TRUK_M3 if RE_CURAH.search(nl) else 0.5)
    if s in UNIT_BULAT:
        return n, s, jml, 1.0
    return n, s, jml, 0.01


def _naik(x, lot):
    return math.ceil(x / lot - 1e-9) * lot


def simulasi(jadwal, ahsp_data, hari_drop):
    """jadwal = [(minggu, tanggal kerja[], {tanggal: [(nama item, vol hari, sat, kel)]})] SEMUA minggu urut;
    ahsp_data = {nama item: {"bahan": [(n, sat, koef)], "tenaga": {nama: koef}}}; hari_drop(tanggal) -> tanggal drop.
    -> drop {tanggal: {(bahan, sat beli): jumlah}}, rekap {(bahan, sat): {"butuh": {mg: x}, "drop": {mg: (tgl, x)},
       "stok": {mg: x}, "lot": lot}}, upah {mg: {tenaga: OH}}"""
    butuh, pertama, upah, nama_tampil = {}, {}, {}, {}
    for k, _, per_hari in jadwal:
        for t in sorted(per_hari):
            for nama, vol, *_ in per_hari[t]:
                e = ahsp_data.get(nama) or {}
                for tn, kf in (e.get("tenaga") or {}).items():
                    upah.setdefault(k, {})[tn] = upah.get(k, {}).get(tn, 0.0) + vol * kf
                for bn, sat, kf in e.get("bahan") or []:
                    kv = konversi(bn, sat, vol * kf)
                    if not kv or kv[2] <= 0:
                        continue
                    # bahan yang sama dengan penulisan berbeda (huruf besar/kecil, spasi) digabung
                    kunci = nama_tampil.setdefault((kv[0].lower(), kv[1]), (kv[0], kv[1]))
                    r = butuh.setdefault(kunci, {"butuh": {}, "drop": {}, "stok": {}, "lot": kv[3]})
                    r["butuh"][k] = r["butuh"].get(k, 0.0) + kv[2]
                    pertama.setdefault((kunci, k), t)
    drop = {}
    urut = [k for k, *_ in jadwal]
    for kunci, r in butuh.items():
        stok = 0.0
        for i, k in enumerate(urut):
            n = r["butuh"].get(k, 0.0)
            if n > 0 and stok + 1e-9 < n:
                jml = _naik(n - stok, r["lot"])
                if r["lot"] >= TRUK_M3:  # pasir / batu: sisa kebutuhan proyek < 1 truk -> sekali drop secukupnya
                    sisa = sum(r["butuh"].get(kk, 0.0) for kk in urut[i:]) - stok
                    if sisa < TRUK_M3:
                        jml = math.floor(sisa + 1e-9) + 1.0  # dibulatkan naik ke m3 utuh berikutnya (0,33 -> 1; 3 -> 4)
                tgl = hari_drop(pertama[(kunci, k)])
                r["drop"][k] = (tgl, jml)
                drop.setdefault(tgl, {})[kunci] = drop.get(tgl, {}).get(kunci, 0.0) + jml
                stok += jml
            stok = max(0.0, stok - n)
            r["stok"][k] = stok
    return drop, butuh, upah


def tulis_breakdown(wb, minggu, item_minggu, ahsp_data, sumber, rekap, upah, nama_sheet="Breakdown Analisa"):
    """Sheet breakdown (openpyxl): tiap item Mingguan -> sumber analisa, koefisien, volume & kebutuhan per minggu
    (rumus volume x koefisien), lalu rekap bahan (kebutuhan, drop, stok) & upah per minggu."""
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter as L
    if nama_sheet in wb.sheetnames:
        wb.remove(wb[nama_sheet])
    ws = wb.create_sheet(nama_sheet)
    tebal, abu = Font(bold=True), PatternFill("solid", fgColor="F2F2F2")
    kuning = PatternFill("solid", fgColor="FFF2CC")
    K0 = 6  # kolom minggu pertama (F)
    mg = [k for k, *_ in minggu]
    ws["B1"] = "BREAKDOWN ANALISA — KEBUTUHAN BAHAN & UPAH PER MINGGU (dari Laporan Mingguan)"
    ws["B1"].font = Font(bold=True, size=12)
    ws["B2"] = ("Volume item = 'dalam minggu ini' di Laporan Mingguan; kebutuhan = volume x koefisien analisa (rumus). "
                "Analisa dari RAB perencanaan (dicocokkan per baris) / AHSP bawaan (tebakan, kuning).")
    kep = ["No", "Uraian pekerjaan / komponen", "Sat", "Koef"] + [f"Mg {k}" for k in mg] + ["Total", "Sumber analisa"]
    r = 4
    for i, v in enumerate(kep, 2):
        c = ws.cell(r, i, v)
        c.font, c.fill, c.alignment = tebal, abu, Alignment(horizontal="center")
    r += 1
    urut = []
    for k in mg:
        for nt, x in sorted((item_minggu.get(k) or {}).items(), key=lambda z: z[1][0]):
            if nt not in urut:
                urut.append(nt)
    sat_item = {nt: x[3] for k in mg for nt, x in (item_minggu.get(k) or {}).items()}
    for no, nt in enumerate(urut, 1):
        e = ahsp_data.get(nt) or {}
        r_item = r
        ws.cell(r, 2, no)
        ws.cell(r, 3, nt).font = tebal
        ws.cell(r, 4, sat_item.get(nt))
        for j, k in enumerate(mg):
            v = (item_minggu.get(k) or {}).get(nt)
            if v and v[2]:
                ws.cell(r, K0 + j, round(v[2], 4))
        ws.cell(r, K0 + len(mg), f"=SUM({L(K0)}{r}:{L(K0 + len(mg) - 1)}{r})")
        src = sumber.get(nt) or ""
        cs = ws.cell(r, K0 + len(mg) + 1, src)
        if "tebakan" in src.lower() or not e:
            cs.fill = kuning
        r += 1
        komp = [("Tenaga", n, "OH", kf) for n, kf in (e.get("tenaga") or {}).items()] + \
               [("Bahan", n, s, kf) for n, s, kf in (e.get("bahan") or [])]
        for jenis, n, s, kf in komp:
            ws.cell(r, 3, f"   {jenis}: {n}")
            ws.cell(r, 4, s)
            ws.cell(r, 5, kf)
            for j in range(len(mg)):
                col = L(K0 + j)
                ws.cell(r, K0 + j, f'=IF(N({col}{r_item})=0,"",{col}{r_item}*$E{r})')
            ws.cell(r, K0 + len(mg), f"=SUM({L(K0)}{r}:{L(K0 + len(mg) - 1)}{r})")
            r += 1
        r += 1
    # rekap bahan: kebutuhan (satuan beli, sebelum dibulatkan), drop (tanggal & jumlah), stok akhir minggu
    r += 1
    ws.cell(r, 2, "REKAP BAHAN & JADWAL DROP (stok: drop hanya bila stok kurang; pasir/batu per truk 8 m3; "
                  "dibulatkan ke atas; H-1, bukan hari Minggu)").font = tebal
    r += 1
    for i, v in enumerate(["", "Bahan", "Sat beli", ""] + [f"Mg {k}" for k in mg], 2):
        c = ws.cell(r, i, v)
        c.font, c.fill = tebal, abu
    r += 1
    for (bn, sat), x in sorted(rekap.items()):
        for lbl, isi in (("butuh", lambda k: round(x["butuh"][k], 2) if x["butuh"].get(k) else None),
                         ("drop", lambda k: (f"{x['drop'][k][1]:g} ({x['drop'][k][0]:%d/%m})"
                                             if k in x["drop"] else None)),
                         ("stok", lambda k: round(x["stok"][k], 2) if x["stok"].get(k) else None)):
            ws.cell(r, 3, bn if lbl == "butuh" else None)
            ws.cell(r, 4, sat if lbl == "butuh" else None)
            ws.cell(r, 5, lbl)
            for j, k in enumerate(mg):
                ws.cell(r, K0 + j, isi(k))
            r += 1
    r += 1
    ws.cell(r, 2, "REKAP UPAH (orang-hari per minggu)").font = tebal
    r += 1
    jenis = sorted({tn for k in mg for tn in (upah.get(k) or {})})
    for tn in jenis:
        ws.cell(r, 3, tn)
        ws.cell(r, 4, "OH")
        for j, k in enumerate(mg):
            v = (upah.get(k) or {}).get(tn)
            if v:
                ws.cell(r, K0 + j, round(v, 2))
        r += 1
    for c, w in ((1, 2), (2, 6), (3, 52), (4, 7), (5, 9)):
        ws.column_dimensions[L(c)].width = w
    for j in range(len(mg) + 1):
        ws.column_dimensions[L(K0 + j)].width = 11
    ws.column_dimensions[L(K0 + len(mg) + 1)].width = 60
    ws.freeze_panes = "F5"
    return ws
