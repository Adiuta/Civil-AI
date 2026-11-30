#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Ekspor hasil Estimasi RAB ke Excel (.xlsx) siap cetak, dan PDF (Excel di Windows / LibreOffice).

Sheet: DASHBOARD, RAB, REKAP, ANALISA, RAP, KEBUTUHAN, JADWAL (+ kurva S), PROGRES (+ kurva S rencana vs realisasi).
Tiap sheet: kop (logo bila ada, nama pelaksana, lokasi & sumber dana), judul, identitas proyek, tabel, dan blok
pengesahan. Angka berasal dari estimasi_hitung (sama persis dengan tampilan aplikasi).
"""
import os
import shutil
import subprocess
import sys
import tempfile

from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

BIRU = "1F3864"
ABU = "F2F2F2"
JUDUL_FILL = PatternFill("solid", fgColor="DDEBF7")
KEPALA_FILL = PatternFill("solid", fgColor=BIRU)
TOTAL_FILL = PatternFill("solid", fgColor="FFF2CC")
GANTT_FILL = PatternFill("solid", fgColor="5B9BD5")
TIPIS = Side(style="thin", color="7F7F7F")
KOTAK = Border(left=TIPIS, right=TIPIS, top=TIPIS, bottom=TIPIS)
RP = '#,##0;[Red]-#,##0;"-"'
RP2 = '#,##0.00;[Red]-#,##0.00;"-"'
PERSEN = '0.00%;[Red]-0.00%;"-"'
ANGKA = '#,##0.0000;[Red]-#,##0.0000;"-"'

SATUAN = ["", "satu", "dua", "tiga", "empat", "lima", "enam", "tujuh", "delapan", "sembilan", "sepuluh", "sebelas"]


def terbilang(n):
    n = int(round(abs(n)))
    if n < 12:
        return SATUAN[n]
    if n < 20:
        return terbilang(n - 10) + " belas"
    if n < 100:
        return (terbilang(n // 10) + " puluh " + terbilang(n % 10)).strip()
    if n < 200:
        return ("seratus " + terbilang(n - 100)).strip()
    if n < 1000:
        return (terbilang(n // 100) + " ratus " + terbilang(n % 100)).strip()
    if n < 2000:
        return ("seribu " + terbilang(n - 1000)).strip()
    for nilai, nama in ((10 ** 12, "triliun"), (10 ** 9, "miliar"), (10 ** 6, "juta"), (1000, "ribu")):
        if n >= nilai:
            return (terbilang(n // nilai) + f" {nama} " + terbilang(n % nilai)).strip()
    return ""


class Lembar:
    """Penulis satu sheet: kursor baris + gaya umum."""

    def __init__(self, wb, nama, lebar, e, judul, logo=None, mendatar=False):
        self.ws = wb.create_sheet(nama)
        self.e = e
        self.n = len(lebar)
        self.lebar = list(lebar)
        for i, w in enumerate(lebar, 1):
            self.ws.column_dimensions[get_column_letter(i)].width = w
        self.r = 1
        ws = self.ws
        ws.sheet_view.showGridLines = False
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.orientation = "landscape" if mendatar else "portrait"
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_options.horizontalCentered = True
        ws.page_margins.left = ws.page_margins.right = 0.4
        ws.page_margins.top, ws.page_margins.bottom = 0.5, 0.6
        ws.oddFooter.center.text = "&P / &N"
        ws.oddFooter.center.size = 8
        self._kop(judul, logo)

    def _kop(self, judul, logo):
        s, ws = self.e.s, self.ws
        akhir = get_column_letter(self.n)
        if logo and os.path.exists(logo):
            try:
                from openpyxl.drawing.image import Image as XLImage
                im = XLImage(logo)
                skala = 52 / max(im.height, 1)
                im.height, im.width = 52, int(im.width * skala)
                ws.add_image(im, "A1")
            except Exception:  # noqa: BLE001
                pass
        self.gabung(1, s.get("pelaksana") or "NAMA PERUSAHAAN / INSTANSI", Font(bold=True, size=14, color=BIRU),
                    "center")
        dana = f"   •   Sumber Dana: {s['dana']}" if s.get("dana") else ""
        self.gabung(2, (s.get("lokasi") or "") + dana, Font(size=9, italic=True), "center")
        for c in range(1, self.n + 1):
            ws.cell(2, c).border = Border(bottom=Side(style="medium", color=BIRU))
        self.gabung(4, judul, Font(bold=True, size=13), "center")
        self.r = 5
        k, w = 1, self.lebar[0]
        while w < 15 and k < self.n - 1:  # kolom label cukup lebar untuk "Tahun Anggaran"
            w += self.lebar[k]
            k += 1
        for lab, v in (("Nama Proyek", s.get("nama")), ("Lokasi", s.get("lokasi")),
                       ("Nomor Dokumen", s.get("nodok")), ("Tahun Anggaran", s.get("tahun"))):
            if v and k > 1:  # kolom pertama sempit: label & isi dalam satu sel gabungan
                ws.merge_cells(start_row=self.r, start_column=1, end_row=self.r, end_column=self.n)
                ws.cell(self.r, 1, f"{lab}  :  {v}").font = Font(size=9, bold=lab == "Nama Proyek")
                self.r += 1
            elif v:
                ws.cell(self.r, 1, lab).font = Font(size=9)
                ws.merge_cells(start_row=self.r, start_column=2, end_row=self.r, end_column=self.n)
                ws.cell(self.r, 2, f":  {v}").font = Font(size=9, bold=lab == "Nama Proyek")
                self.r += 1
        self.r += 1
        ws.print_title_rows = None
        _ = akhir

    def gabung(self, r, teks, font=None, rata="left", c1=1, c2=None, fill=None, tinggi=None):
        c2 = c2 or self.n
        if c2 > c1:
            self.ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
        c = self.ws.cell(r, c1, teks)
        if font:
            c.font = font
        c.alignment = Alignment(horizontal=rata, vertical="center", wrap_text=True)
        if fill:
            for k in range(c1, c2 + 1):
                self.ws.cell(r, k).fill = fill
        if tinggi:
            self.ws.row_dimensions[r].height = tinggi
        return c

    def kepala(self, judul, nomor=True):
        ws = self.ws
        for i, t in enumerate(judul, 1):
            c = ws.cell(self.r, i, t)
            c.font = Font(bold=True, color="FFFFFF", size=9)
            c.fill = KEPALA_FILL
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = KOTAK
        ws.row_dimensions[self.r].height = 30
        awal = self.r
        self.r += 1
        if nomor:
            for i in range(1, len(judul) + 1):
                c = ws.cell(self.r, i, f"({i})")
                c.font = Font(size=7, italic=True)
                c.alignment = Alignment(horizontal="center")
                c.border = KOTAK
                c.fill = PatternFill("solid", fgColor=ABU)
            self.r += 1
        ws.print_title_rows = f"{awal}:{self.r - 1}"

    def baris(self, nilai, fmt=None, tebal=False, fill=None, rata=None, bungkus=(), ukuran=9):
        ws = self.ws
        for i, v in enumerate(nilai, 1):
            c = ws.cell(self.r, i, v)
            c.border = KOTAK
            c.font = Font(bold=tebal, size=ukuran)
            f = (fmt or {}).get(i)
            if f:
                c.number_format = f
            h = (rata or {}).get(i)
            c.alignment = Alignment(horizontal=h, vertical="top", wrap_text=i in bungkus)
            if fill:
                c.fill = fill
        self.r += 1
        return self.r - 1

    def label_nilai(self, label, nilai, fmt=RP, c_lab=1, c_nilai=None, tebal=False, fill=None):
        ws = self.ws
        c_nilai = c_nilai or self.n
        if c_nilai - 1 > c_lab:
            ws.merge_cells(start_row=self.r, start_column=c_lab, end_row=self.r, end_column=c_nilai - 1)
        a = ws.cell(self.r, c_lab, label)
        a.font = Font(bold=tebal, size=9)
        a.alignment = Alignment(horizontal="right" if c_lab == 1 else "left", vertical="center", wrap_text=True)
        b = ws.cell(self.r, c_nilai, nilai)
        b.number_format = fmt
        b.font = Font(bold=tebal, size=9)
        for k in range(c_lab, c_nilai + 1):
            ws.cell(self.r, k).border = KOTAK
            if fill:
                ws.cell(self.r, k).fill = fill
        self.r += 1

    def _blok_ttd(self, per):
        return _blok_ttd_lembar(self.lebar, per)

    def catatan(self, teks, miring=True):
        self.gabung(self.r, teks, Font(size=8, italic=miring), "left", tinggi=max(15, 12 * (1 + len(teks) // 120)))
        self.r += 1

    def pengesahan(self):
        s, ws = self.e.s, self.ws
        pihak = [p for p in s["pengesahan"] if p.get("tampil")]
        if not pihak:
            return
        self.r += 1
        if s.get("kota_tgl"):
            self.gabung(self.r, s["kota_tgl"], Font(size=9), "center", c1=max(1, self.n - (self.n // 3)), c2=self.n)
            self.r += 1
        blok = self._blok_ttd(min(3, len(pihak)))
        per = len(blok)
        for awal in range(0, len(pihak), per):
            grup = pihak[awal:awal + per]
            for j, p in enumerate(grup):
                c1, c2 = blok[j]
                r = self.r
                for k, (teks, f) in enumerate(((p.get("jabatan", ""), Font(size=9)), ("", None), ("", None),
                                               ("", None),
                                               (f"(  {p['nama']}  )" if p.get("nama") else "(  ........................  )",
                                                Font(size=9, bold=True, underline="single")),
                                               (p.get("instansi", ""), Font(size=9)),
                                               (f"NIP. {p['nip']}" if p.get("nip") else "", Font(size=9)))):
                    if teks:
                        if c2 > c1:
                            ws.merge_cells(start_row=r + k, start_column=c1, end_row=r + k, end_column=c2)
                        c = ws.cell(r + k, c1, teks)
                        c.font = f
                        c.alignment = Alignment(horizontal="center", wrap_text=True)
            self.r += 8


def _blok_ttd_lembar(lebar, per):
    """Bagi kolom menjadi `per` kelompok berurutan (menurut posisi tengah kolom); tiap kelompok >= 18 lebar."""
    tot = sum(lebar)
    while per > 1:
        grup, x = [[] for _ in range(per)], 0
        for i, w in enumerate(lebar, 1):
            grup[min(per - 1, int((x + w / 2) / (tot / per)))].append(i)
            x += w
        if all(g and sum(lebar[i - 1] for i in g) >= 18 for g in grup):
            return [(g[0], g[-1]) for g in grup]
        per -= 1
    return [(1, len(lebar))]


def _logo(e):
    p = e.s.get("logo") or ""
    return p if p and os.path.exists(p) else None


# ------------------------------------------------------------------ sheet
def lembar_dashboard(wb, e):
    L = Lembar(wb, "DASHBOARD", [34, 20, 12, 4, 46, 20, 10], e, "DASHBOARD PROYEK", _logo(e))
    d = e.dashboard()
    ws = L.ws
    blok = [
        ("NILAI RAB (excl. PPN)", d["total"], RP), (f"PPN ({e.s['ppn']:.0%})", d["ppn"], RP),
        ("NILAI TOTAL (incl. PPN)", d["total_ppn"], RP), ("Jumlah item pekerjaan", d["n_item"], "0"),
        ("Jumlah kelompok pekerjaan", d["n_kelompok"], "0"), ("Rata-rata biaya per item", d["rata_item"], RP),
        ("", None, None),
        ("KOMPOSISI BIAYA LANGSUNG", None, None),
        ("Upah / Tenaga", d["komp"]["Upah"], RP), ("Material / Bahan", d["komp"]["Bahan"], RP),
        ("Alat / Peralatan", d["komp"]["Alat"], RP), ("Total biaya langsung", d["komp_total"], RP),
        ("Overhead & Profit + item tanpa rincian AHSP", d["total"] - d["komp_total"], RP),
        ("", None, None),
        ("RENCANA PELAKSANAAN (RAP)", None, None),
        ("Total RAP (biaya pelaksanaan)", d["total_rap"], RP), ("Laba kotor (RAB − RAP)", d["laba"], RP),
        ("Margin laba", d["margin"] or 0, PERSEN), (e.rap["status_teks"], None, None),
        ("", None, None),
        ("KEBUTUHAN SUMBER DAYA", None, None),
        ("Nilai kebutuhan upah", d["kebutuhan"]["Upah"], RP), ("Nilai kebutuhan bahan", d["kebutuhan"]["Bahan"], RP),
        ("Nilai kebutuhan alat", d["kebutuhan"]["Alat"], RP),
        ("", None, None),
        ("JADWAL & REALISASI", None, None),
        ("Lama pelaksanaan", d["periode"], "@"), ("Kumulatif rencana akhir", d["rencana_akhir"], PERSEN),
        ("Realisasi kumulatif", d["progres"]["realisasi"], PERSEN),
        ("Deviasi vs rencana", d["progres"]["deviasi"], PERSEN),
        ("Nilai prestasi", d["progres"]["prestasi"], RP), (e.progres_status, None, None),
        ("", None, None),
        ("PEMERIKSAAN OTOMATIS", None, None),
        ("Judul kelompok kembar", d["cek"]["judul_kembar"], "0"),
        ("Volume janggal (teks / negatif)", d["cek"]["volume_janggal"], "0"),
        ("Komponen dipakai tanpa harga", d["cek"]["tanpa_harga"], "0"),
        ("Kode AHSP tidak ada di database", d["cek"]["kode_tidak_ada"], "0"),
        (d["cek_status"], None, None),
    ]
    r0 = L.r
    for lab, v, f in blok:
        if f is None and lab and v is None:
            tebal = lab.isupper()
            ws.cell(L.r, 1, lab).font = Font(bold=True, size=10 if tebal else 9, color=BIRU if tebal else "000000",
                                             italic=not tebal)
        elif lab:
            ws.cell(L.r, 1, lab).font = Font(size=9)
            c = ws.cell(L.r, 2, v)
            c.number_format = f
            c.font = Font(size=9, bold=True)
        L.r += 1
    # biaya per kelompok (kanan)
    r = r0
    for i, t in enumerate(("KELOMPOK PEKERJAAN", "JUMLAH (Rp)", "%"), 5):
        c = ws.cell(r, i, t)
        c.font, c.fill = Font(bold=True, color="FFFFFF", size=9), KEPALA_FILL
        c.border = KOTAK
    for k in e.kelompok:
        r += 1
        for i, (v, f) in enumerate(((k["nama"], None), (k["jumlah"], RP), (k["bobot"], PERSEN)), 5):
            c = ws.cell(r, i, v)
            c.border = KOTAK
            c.font = Font(size=9)
            if f:
                c.number_format = f
    L.r += 1
    sumber = f"daftar harga daerah {e.daerah}" if e.daerah else "harga dasar Database AHSP aplikasi"
    if e.p.get("harga"):
        sumber += f" + {len(e.p['harga'])} harga khusus proyek"
    L.catatan(f"Angka memakai {sumber}. Periksa harga satuan dasar sebelum dipakai untuk dokumen resmi.")


def lembar_rab(wb, e):
    L = Lembar(wb, "RAB", [6, 52, 13, 8, 11, 16, 18], e, "RENCANA ANGGARAN BIAYA (RAB)", _logo(e))
    L.kepala(["NO", "URAIAN PEKERJAAN", "KODE AHSP", "SATUAN", "VOLUME", "HARGA SATUAN (Rp)", "JUMLAH (Rp)"])
    fmt = {5: "#,##0.00", 6: RP, 7: RP2}
    for x in e.baris:
        if x["judul_baris"]:
            L.baris(["", x["uraian"], "", "", "", "", ""], tebal=True, fill=JUDUL_FILL, bungkus=(2,))
        elif x["item"]:
            L.baris([x["no"], x["uraian"], x["kode"] if x["manual"] is None else "(manual)", x["satuan"],
                     x["vol"], x["harga"], x["jumlah"]], fmt, rata={1: "center", 3: "center", 4: "center"},
                    bungkus=(2,))
        elif x["uraian"]:
            L.baris(["", x["uraian"], "", "", "", "", ""], bungkus=(2,))
    L.label_nilai("JUMLAH", e.total, RP2, tebal=True, fill=TOTAL_FILL)
    L.label_nilai(f"PPN {e.s['ppn']:.0%}", e.ppn, RP)
    L.label_nilai("TOTAL", e.total_ppn, RP, tebal=True, fill=TOTAL_FILL)
    L.label_nilai("DIBULATKAN", round(e.total_ppn, -3) if e.total_ppn >= 1000 else e.total_ppn, RP, tebal=True)
    t = terbilang(round(e.total_ppn, -3) if e.total_ppn >= 1000 else e.total_ppn)
    L.catatan(f"Terbilang: {t.capitalize()} rupiah" if t else "")
    L.pengesahan()


def lembar_rekap(wb, e):
    L = Lembar(wb, "REKAP", [6, 58, 20, 12], e, "REKAPITULASI RENCANA ANGGARAN BIAYA", _logo(e))
    L.kepala(["NO", "URAIAN PEKERJAAN (per kelompok)", "JUMLAH (Rp)", "BOBOT (%)"])
    for i, k in enumerate(e.kelompok, 1):
        L.baris([i, k["nama"], k["jumlah"], k["bobot"]], {3: RP2, 4: PERSEN}, rata={1: "center"}, bungkus=(2,))
    L.label_nilai("JUMLAH", e.total, RP2, c_nilai=3, tebal=True, fill=TOTAL_FILL)
    L.label_nilai(f"PPN {e.s['ppn']:.0%}", e.ppn, RP, c_nilai=3)
    L.label_nilai("TOTAL", e.total_ppn, RP, c_nilai=3, tebal=True, fill=TOTAL_FILL)
    L.r += 1
    L.gabung(L.r, "KOMPOSISI BIAYA LANGSUNG (Upah · Material · Alat)", Font(bold=True, size=9))
    L.r += 1
    tot = e.komp_total or 1
    for lab, v in (("Upah / Tenaga", e.komp["Upah"]), ("Material / Bahan", e.komp["Bahan"]),
                   ("Alat / Peralatan", e.komp["Alat"])):
        L.baris(["", lab, v, v / tot if e.komp_total else 0], {3: RP2, 4: PERSEN})
    L.baris(["", "TOTAL BIAYA LANGSUNG", e.komp_total, 1 if e.komp_total else 0], {3: RP2, 4: PERSEN}, tebal=True)
    L.baris(["", "Overhead & Profit + item tanpa rincian AHSP", e.total - e.komp_total, None], {3: RP2})
    L.pengesahan()


def lembar_analisa(wb, e):
    L = Lembar(wb, "ANALISA", [12, 50, 8, 11, 15, 16], e, "ANALISA HARGA SATUAN PEKERJAAN TERPAKAI", _logo(e))
    L.kepala(["KODE", "URAIAN ANALISA / KOMPONEN", "SAT", "KOEFISIEN", "HARGA SATUAN (Rp)", "JUMLAH (Rp)"])
    oh = float(e.s.get("oh") or 0)
    for a in e.analisa_dipakai:
        L.baris([a["kode"], a["nama"], a["satuan"], None, e.harga_satuan(a["kode"]), None], {5: RP},
                tebal=True, fill=JUDUL_FILL, bungkus=(2,))
        bl = e.biaya_langsung(a["kode"])
        for kat, lab in (("Upah", "A. TENAGA"), ("Bahan", "B. BAHAN"), ("Alat", "C. PERALATAN")):
            rinci = [z for z in bl["rinci"] if (z[2] if z[2] in ("Upah", "Bahan", "Alat") else "Bahan") == kat]
            if not rinci:
                continue
            L.baris(["", lab, "", None, None, None], tebal=True, ukuran=8)
            for kh, nama, _, sat, koef, harga, jml in rinci:
                L.baris([kh, nama, sat, koef, harga, jml], {4: ANGKA, 5: RP2, 6: RP2}, bungkus=(2,), ukuran=8)
        L.baris(["", "D. Jumlah biaya langsung (A + B + C)", "", None, None, bl["jumlah"]], {6: RP2}, ukuran=8,
                tebal=True)
        L.baris(["", f"E. Overhead & Profit {oh:.0%} × D", "", None, None, bl["jumlah"] * oh], {6: RP2}, ukuran=8)
        L.baris(["", f"F. Harga satuan pekerjaan (D + E, dibulatkan {int(e.s.get('bulat') or 1):,})".replace(",", "."),
                 "", None, None, e.harga_satuan(a["kode"])], {6: RP}, ukuran=8, tebal=True, fill=TOTAL_FILL)
        L.r += 1
    if not e.analisa_dipakai:
        L.catatan("Belum ada analisa AHSP yang dipakai di RAB.")


def lembar_rap(wb, e):
    L = Lembar(wb, "RAP", [5, 40, 7, 10, 14, 16, 15, 15, 13, 13, 16, 15, 9], e,
               "RENCANA ANGGARAN PELAKSANAAN (RAP)", _logo(e), mendatar=True)
    r = e.s["rap"]
    L.catatan(f"Parameter: Upah {r['fupah']:.0%} · Bahan {r['fbahan']:.0%} · Alat {r['falat']:.0%} · "
              f"Lain {r['flain']:.0%} · Overhead {r['ohp']:.0%} · Risiko {r['risk']:.0%} · "
              f"Target margin {r['target']:.1%}", miring=False)
    L.kepala(["NO", "URAIAN PEKERJAAN", "SAT", "VOLUME", "HARGA SAT. RAB (Rp)", "JUMLAH RAB (Rp)", "UPAH (Rp)",
              "BAHAN (Rp)", "ALAT (Rp)", "LAIN / SUBKON (Rp)", "JUMLAH RAP (Rp)", "LABA (Rp)", "MARGIN"])
    fmt = {4: "#,##0.00", 5: RP, 6: RP2, 7: RP2, 8: RP2, 9: RP2, 10: RP2, 11: RP2, 12: RP2, 13: PERSEN}
    for x in e.baris:
        if x["judul_baris"]:
            g = [y for y in e.items if y["judul"] == x["uraian"]]
            s = {k: sum(y[k] for y in g) for k in ("rab", "rap_u", "rap_b", "rap_a", "rap_l", "rap", "laba")}
            L.baris(["", x["uraian"], "", None, None, s["rab"], s["rap_u"], s["rap_b"], s["rap_a"], s["rap_l"],
                     s["rap"], s["laba"], s["laba"] / s["rab"] if s["rab"] else None], fmt, tebal=True,
                    fill=JUDUL_FILL, bungkus=(2,))
        elif x["item"]:
            rr = L.baris([x["no"], x["uraian"], x["satuan"], x["vol"], x["harga"], x["rab"], x["rap_u"], x["rap_b"],
                          x["rap_a"], x["rap_l"], x["rap"], x["laba"], x["margin"]], fmt, rata={1: "center"},
                         bungkus=(2,))
            if x["laba"] < 0 or (x["margin"] is not None and x["margin"] < r["target"]):
                for c in (12, 13):
                    L.ws.cell(rr, c).font = Font(size=9, bold=True, color="C00000")
    t = e.rap
    L.baris(["", "JUMLAH BIAYA LANGSUNG PELAKSANAAN", "", None, None, t["rab"], t["rap_u"], t["rap_b"], t["rap_a"],
             t["rap_l"], t["rap"], t["laba_langsung"], t["laba_langsung"] / t["rab"] if t["rab"] else None], fmt,
            tebal=True, fill=TOTAL_FILL)
    for lab, v, f, tb in ((f"Overhead Pelaksanaan {r['ohp']:.0%}", t["overhead"], RP, False),
                          (f"Cadangan Risiko {r['risk']:.0%}", t["risiko"], RP, False),
                          ("TOTAL RAP (rencana biaya pelaksanaan)", t["total_rap"], RP2, True),
                          ("NILAI RAB (excl. PPN — pembanding)", t["nilai_rab"], RP2, False),
                          ("LABA KOTOR (RAB − RAP)", t["laba"], RP2, True),
                          ("MARGIN LABA TERHADAP RAB", t["margin"] or 0, PERSEN, True)):
            L.label_nilai(lab, v, f, c_nilai=11, tebal=tb)
    L.catatan(t["status_teks"], miring=False)
    L.r += 1
    L.gabung(L.r, "KOMPOSISI BIAYA PELAKSANAAN", Font(bold=True, size=9), c2=6)
    L.r += 1
    for lab, v in (("Upah / Tenaga Kerja", t["rap_u"]), ("Bahan / Material", t["rap_b"]),
                   ("Alat / Peralatan", t["rap_a"]), ("Lain-lain / Subkontrak", t["rap_l"]),
                   ("TOTAL BIAYA LANGSUNG", t["rap"])):
        L.ws.cell(L.r, 2, lab).font = Font(size=9, bold=lab.startswith("TOTAL"))
        L.ws.cell(L.r, 6, v).number_format = RP2
        L.ws.cell(L.r, 7, v / t["rap"] if t["rap"] else 0).number_format = PERSEN
        L.r += 1
    L.r += 1
    L.gabung(L.r, "SUMBER LABA — REKONSILIASI RAB → RAP", Font(bold=True, size=9), c2=6)
    L.r += 1
    for lab, v in (("Overhead & Profit yang tertanam di harga satuan RAB", t["ohp"]),
                   ("Efisiensi pelaksanaan (biaya langsung RAB − biaya langsung RAP)", t["efisiensi"]),
                   (f"Dikurangi: Overhead Pelaksanaan {r['ohp']:.0%}", -t["overhead"]),
                   (f"Dikurangi: Cadangan Risiko {r['risk']:.0%}", -t["risiko"]),
                   ("LABA KOTOR", t["rekon"])):
        L.ws.cell(L.r, 2, lab).font = Font(size=9, bold=lab == "LABA KOTOR")
        L.ws.cell(L.r, 6, v).number_format = RP2
        L.r += 1
    L.catatan("RAP disusun otomatis dari RAB: Upah/Bahan/Alat = pecahan AHSP tiap item × volume × faktor pelaksanaan. "
              "Item berharga manual masuk Lain-lain/Subkontrak. Nilai bersifat rencana, bukan realisasi.")
    L.pengesahan()


def lembar_kebutuhan(wb, e):
    L = Lembar(wb, "KEBUTUHAN", [6, 10, 46, 10, 8, 14, 15, 18], e, "REKAP KEBUTUHAN BAHAN, UPAH & ALAT", _logo(e))
    L.catatan("Volume adalah kebutuhan KOTOR sesuai koefisien AHSP — belum termasuk faktor susut, sisa potongan, "
              "atau cadangan lapangan.")
    L.kepala(["NO", "KODE", "NAMA KOMPONEN", "KATEGORI", "SAT", "KEBUTUHAN", "HARGA SAT. (Rp)", "JUMLAH (Rp)"])
    for i, z in enumerate(e.kebutuhan, 1):
        L.baris([i, z["kode"], z["nama"], z["kategori"], z["satuan"], z["kebutuhan"], z["harga"], z["jumlah"]],
                {6: "#,##0.0000", 7: RP, 8: RP2}, rata={1: "center", 4: "center", 5: "center"}, bungkus=(3,))
    kt = e.kebutuhan_total
    for lab, v in (("JUMLAH KEBUTUHAN UPAH / TENAGA KERJA", kt["Upah"]), ("JUMLAH KEBUTUHAN BAHAN / MATERIAL",
                                                                          kt["Bahan"]),
                   ("JUMLAH KEBUTUHAN ALAT / PERALATAN", kt["Alat"])):
        L.label_nilai(lab, v, RP2)
    tot = sum(kt.values())
    L.label_nilai("TOTAL NILAI KEBUTUHAN", tot, RP2, tebal=True, fill=TOTAL_FILL)
    L.label_nilai("Biaya langsung menurut REKAP (pembanding)", e.komp_total, RP2)
    L.catatan("COCOK — dua jalur perhitungan menghasilkan angka yang sama." if abs(tot - e.komp_total) < 1 else
              "PERHATIAN: total kebutuhan berbeda dengan biaya langsung REKAP.", miring=False)
    L.pengesahan()


def _grafik(ws, judul, kategori, seri, posisi, lebar=22, tinggi=7):
    ch = LineChart()
    ch.title = judul
    ch.y_axis.title = "Kumulatif (%)"
    ch.y_axis.number_format = "0%"
    ch.y_axis.scaling.min, ch.y_axis.scaling.max = 0, 1
    ch.width, ch.height = lebar, tinggi
    for ref, putus in seri:
        ch.add_data(ref, titles_from_data=True, from_rows=True)
        if putus:
            ch.series[-1].graphicalProperties.line.dashStyle = "dash"
        ch.series[-1].smooth = False
    ch.set_categories(kategori)
    ws.add_chart(ch, posisi)


def lembar_jadwal(wb, e):
    n = e.n_periode
    L = Lembar(wb, "JADWAL", [5, 36, 8, 7, 7] + [6.5] * n, e, "TIME SCHEDULE & KURVA-S RENCANA", _logo(e),
               mendatar=True)
    unit = e.s["jadwal"].get("unit") or "Periode"
    L.kepala(["NO", "KELOMPOK PEKERJAAN", "BOBOT (%)", "MULAI", "DURASI"] + [f"{unit[:1]}{p}" for p in range(1, n + 1)],
             nomor=False)
    lab = L.baris(["", "", "", "", ""] + [t or f"{unit[:1]}{p}" for p, t in enumerate(e.label_periode, 1)],
                  rata={i: "center" for i in range(6, 6 + n)}, ukuran=7)
    for i, b in enumerate(e.jadwal, 1):
        rr = L.baris([i, b["nama"], b["bobot"], b["mulai"], b["durasi"]] + [v or None for v in b["periode"]],
                     {3: PERSEN, **{c: "0.00%" for c in range(6, 6 + n)}}, rata={1: "center", 4: "center",
                                                                                5: "center"}, bungkus=(2,), ukuran=8)
        for p, v in enumerate(b["periode"]):
            if v:
                L.ws.cell(rr, 6 + p).fill = GANTT_FILL
                L.ws.cell(rr, 6 + p).font = Font(size=7, color="FFFFFF")
    L.baris(["", "RENCANA PER PERIODE (%)", None, "", ""] + e.rencana, {c: "0.00%" for c in range(6, 6 + n)},
            tebal=True, fill=TOTAL_FILL, ukuran=8)
    r_kum = L.baris(["", "Rencana", None, "", ""] + e.rencana_kum, {c: "0.00%" for c in range(6, 6 + n)},
                    tebal=True, fill=TOTAL_FILL, ukuran=8)
    L.baris(["", "KUMULATIF RENCANA (Rp)", None, "", ""] + e.rencana_rp, {c: '#,##0,,"jt"' for c in range(6, 6 + n)},
            ukuran=7)
    _grafik(L.ws, "Kurva-S Rencana", Reference(L.ws, min_col=6, max_col=5 + n, min_row=lab),
            [(Reference(L.ws, min_col=2, max_col=5 + n, min_row=r_kum), False)], f"B{L.r + 1}")
    L.ws.cell(r_kum, 2).value = "KUMULATIF RENCANA (%)"
    L.ws.page_setup.fitToHeight = 1
    L.r += 15
    L.catatan(e.jadwal_status, miring=False)
    L.pengesahan()


def lembar_progres(wb, e):
    n = e.n_periode
    L = Lembar(wb, "PROGRES", [5, 34, 8, 9, 9, 9] + [6.5] * n, e, "LAPORAN PROGRES — REALISASI LAPANGAN", _logo(e),
               mendatar=True)
    unit = e.s["jadwal"].get("unit") or "Periode"
    L.catatan(f"Periode laporan terakhir: {e.p_lapor or '-'}  ·  isian = persen penyelesaian KUMULATIF tiap kelompok.",
              miring=False)
    L.kepala(["NO", "KELOMPOK PEKERJAAN", "BOBOT (%)", "RENCANA s/d kini", "REALISASI s/d kini", "DEVIASI"]
             + [f"{unit[:1]}{p}" for p in range(1, n + 1)], nomor=False)
    r_lab = L.baris([""] * 6 + [t or f"{unit[:1]}{p}" for p, t in enumerate(e.label_periode, 1)], rata={i: "center" for i in range(7, 7 + n)}, ukuran=7)
    for i, g in enumerate(e.progres, 1):
        rr = L.baris([i, g["nama"], g["bobot"], g["rencana"], g["realisasi"], g["deviasi"]] + g["real"],
                     {3: PERSEN, 4: PERSEN, 5: PERSEN, 6: PERSEN, **{c: "0%" for c in range(7, 7 + n)}},
                     rata={1: "center"}, bungkus=(2,), ukuran=8)
        if g["deviasi"] < -0.0005:
            L.ws.cell(rr, 6).font = Font(size=8, bold=True, color="C00000")
    r1 = L.baris(["", "Rencana", None, None, None, None] + e.rencana_kum,
                 {c: "0.00%" for c in range(7, 7 + n)}, tebal=True, fill=TOTAL_FILL, ukuran=8)
    r2 = L.baris(["", "Realisasi", None, None, None, None] + e.real_kum,
                 {c: "0.00%" for c in range(7, 7 + n)}, tebal=True, fill=TOTAL_FILL, ukuran=8)
    L.baris(["", "DEVIASI (%)", None, None, None, None] + e.deviasi, {c: "0.00%" for c in range(7, 7 + n)}, ukuran=8)
    L.baris(["", "NILAI PRESTASI (Rp)", None, None, None, None] + e.prestasi,
            {c: '#,##0,,"jt"' for c in range(7, 7 + n)}, ukuran=7)
    kat = Reference(L.ws, min_col=7, max_col=6 + n, min_row=r_lab)
    _grafik(L.ws, "Kurva-S Rencana vs Realisasi", kat,
            [(Reference(L.ws, min_col=2, max_col=6 + n, min_row=r1), False),
             (Reference(L.ws, min_col=2, max_col=6 + n, min_row=r2), True)], f"B{L.r + 1}")
    L.ws.cell(r1, 2).value, L.ws.cell(r2, 2).value = "RENCANA KUMULATIF (%)", "REALISASI KUMULATIF (%)"
    L.ws.page_setup.fitToHeight = 1
    L.r += 15
    L.catatan(e.progres_status, miring=False)
    rp = e.ringkas_progres
    for lab, v, f in (("Rencana kumulatif", rp["rencana"], PERSEN), ("Realisasi kumulatif", rp["realisasi"], PERSEN),
                      ("Deviasi", rp["deviasi"], PERSEN), ("Nilai prestasi (Rp)", rp["prestasi"], RP),
                      ("Sisa nilai pekerjaan (Rp)", rp["sisa"], RP)):
        L.ws.cell(L.r, 2, lab).font = Font(size=9)
        L.ws.merge_cells(start_row=L.r, start_column=3, end_row=L.r, end_column=5)
        c = L.ws.cell(L.r, 3, v)
        c.number_format, c.font = f, Font(size=9, bold=True)
        c.alignment = Alignment(horizontal="right")
        L.r += 1
    L.catatan("Nilai prestasi = bobot realisasi × nilai RAB (belum termasuk PPN, retensi, dan uang muka) — dasar hitung "
              "termin, bukan berita acara.")
    L.pengesahan()


LEMBAR = (("dashboard", "Dashboard", lembar_dashboard), ("rab", "RAB", lembar_rab), ("rekap", "Rekap", lembar_rekap),
          ("analisa", "Analisa terpakai", lembar_analisa), ("rap", "RAP", lembar_rap),
          ("kebutuhan", "Kebutuhan", lembar_kebutuhan), ("jadwal", "Jadwal / Kurva-S", lembar_jadwal),
          ("progres", "Progres", lembar_progres))


def tulis(e, path, bagian=None):
    """Tulis workbook hasil estimasi. bagian: daftar kunci LEMBAR (None = semua)."""
    wb = Workbook()
    wb.remove(wb.active)
    for k, _, fn in LEMBAR:
        if bagian is None or k in bagian:
            fn(wb, e)
    wb.properties.creator = ""
    wb.properties.title = "Estimasi RAB"
    tmp = os.path.join(tempfile.mkdtemp(prefix="estimasi_"), "hasil.xlsx")
    wb.save(tmp)
    os.makedirs(os.path.dirname(os.path.abspath(path)) or ".", exist_ok=True)
    shutil.copyfile(tmp, path)
    shutil.rmtree(os.path.dirname(tmp), ignore_errors=True)
    return path


def ke_pdf(xlsx, pdf):
    """Seluruh workbook -> satu PDF. Windows: Microsoft Excel; selain itu / bila gagal: LibreOffice."""
    kerja = tempfile.mkdtemp(prefix="estimasi_pdf_")
    src = os.path.join(kerja, "estimasi.xlsx")
    shutil.copyfile(xlsx, src)
    out = os.path.join(kerja, "estimasi.pdf")
    galat = None
    if sys.platform.startswith("win"):
        try:
            import pythoncom
            import win32com.client as win32
            pythoncom.CoInitialize()
            xl = win32.DispatchEx("Excel.Application")
            xl.Visible = False
            xl.DisplayAlerts = False
            try:
                wb = xl.Workbooks.Open(src)
                wb.ExportAsFixedFormat(0, out)
                wb.Close(False)
            finally:
                xl.Quit()
        except Exception as ex:  # noqa: BLE001
            galat = ex
    if not os.path.exists(out):
        import kantor
        exe = kantor._cari_soffice()
        if not exe:
            raise RuntimeError(f"Tidak bisa membuat PDF: Microsoft Excel / LibreOffice tidak tersedia ({galat}).")
        subprocess.run([exe, "--headless", "--convert-to", "pdf", "--outdir", kerja, src], check=False,
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=600)
    if not os.path.exists(out):
        raise RuntimeError(f"Gagal membuat PDF ({galat or 'konversi gagal'}).")
    shutil.copyfile(out, pdf)
    shutil.rmtree(kerja, ignore_errors=True)
    return pdf
