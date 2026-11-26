#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Penghubung ke program spreadsheet untuk mengisi template laporan fisik TANPA merusak rumus, grafik, gambar:
  - Windows + Microsoft Excel  : COM (pywin32)            -> KantorExcel
  - LibreOffice (Linux/Windows): UNO (soffice --headless) -> KantorLibre
Semua alamat 1-based (baris, kolom) seperti Excel. Rumus ditulis dalam sintaks Excel (koma, 'Sheet'!A1);
KantorLibre mengubahnya ke sintaks UNO.

    with buka("template.xlsx") as k:      # memilih Excel bila ada, kalau tidak LibreOffice
        k.sisip_baris("RAB ", 17, 5)
        k.tulis("RAB ", 16, 3, "Pasang papan nama")
        k.simpan("hasil.xlsx")
"""
import datetime as dt
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time

IS_WIN = sys.platform.startswith("win")


class GagalKantor(Exception):
    pass


def cek_folder_tulis(path_file):
    """Pastikan folder file hasil ada & bisa ditulisi (buat bila belum ada). Gagal -> SystemExit dengan penjelasan
    (mis. folder Google Drive 'Other computers' = cadangan komputer lain, hanya-baca dari PC ini)."""
    folder = os.path.dirname(os.path.abspath(path_file))
    try:
        os.makedirs(folder, exist_ok=True)
        fd, uji = tempfile.mkstemp(prefix="~uji_tulis_", suffix=".tmp", dir=folder)
        os.close(fd)
        os.remove(uji)
    except OSError as e:
        saran = ("Folder 'Other computers' di Google Drive berisi cadangan dari komputer lain dan tidak bisa "
                 "ditulisi dari PC ini. " if "other computers" in folder.lower() else "")
        raise SystemExit(f"Folder hasil tidak bisa ditulisi:\n  {folder}\n  ({e.strerror or e})\n{saran}"
                         "Pilih folder lain untuk menyimpan hasil (mis. folder di 'My Drive' / 'Drive Saya' atau "
                         "folder lokal seperti Documents), lalu ulangi.")
    return folder


def format_sumber(path, sheet, baris, kolom):
    """Format baris sumber (openpyxl): {r: {"tinggi": pt, "sembunyi": bool, "sel": {c: {tebal, miring, garis, rata,
    indent}}}} untuk baris `baris` & kolom `kolom` (nomor kolom sumber)."""
    import openpyxl
    wb = openpyxl.load_workbook(path)
    if sheet not in wb.sheetnames:
        return {}
    ws = wb[sheet]
    bawaan = ws.sheet_format.defaultRowHeight or 15
    rata = {"left": "kiri", "center": "tengah", "centerContinuous": "tengah", "right": "kanan"}  # umum: biarkan
    hasil = {}
    for r in set(x for x in baris if x):
        rd = ws.row_dimensions[r] if r in ws.row_dimensions else None
        sel = {}
        for c in kolom:
            if isinstance(c, tuple):  # beberapa calon kolom (mis. uraian grup di C, item di D): sel yang berisi
                c_ = next((x for x in c if ws.cell(r, x).value not in (None, "")), c[0])
                cell = ws.cell(r, c_)
            else:
                cell = ws.cell(r, c)
            f, al = cell.font, cell.alignment
            sel[c] = {"tebal": bool(f.b), "miring": bool(f.i), "garis": bool(f.u and f.u != "none"),
                      "rata": rata.get(al.horizontal, None), "indent": int(al.indent or 0)}
        hasil[r] = {"tinggi": (rd.height if rd is not None and rd.height else bawaan),
                    "sembunyi": bool(rd is not None and rd.hidden), "sel": sel}
    wb.close()
    return hasil


def ikut_format(k, sh_dst, path_src, sh_src, pasangan, kolom, log=print, tinggi=False, celah=()):
    """Format baris tujuan mengikuti baris sumber (RAB -> MC-0 -> TS -> Mingguan): tebal / miring / garis bawah,
    rata & indent tiap kolom isian dan sembunyi / tampil. Tinggi baris TIDAK diubah (tinggi template), kecuali
    tinggi=True.
    pasangan = [(baris tujuan, baris sumber)], kolom = [(kolom sumber | (calon kolom, ...), kolom tujuan)];
    celah = baris tujuan tanpa pasangan (pemisah / jumlah): tingginya = tinggi baris sumber di atasnya."""
    try:
        fm = format_sumber(path_src, sh_src, [s for _, s in pasangan], [a for a, _ in kolom])
    except Exception as e:  # noqa: BLE001
        log(f"  * format baris sumber '{sh_src}' tidak terbaca ({e}): format template dipakai")
        return 0
    n = 0
    for r_dst, r_src in pasangan:
        f = fm.get(r_src)
        if not f:
            continue
        for c_src, c_dst in kolom:
            x = f["sel"].get(c_src)
            if x:
                k.format_sel(sh_dst, r_dst, c_dst, tebal=x["tebal"], miring=x["miring"], garis=x["garis"],
                             rata=x["rata"] if c_dst <= 4 else None, indent=x["indent"] if c_dst <= 4 else None)
        if tinggi and f["tinggi"]:
            k.tinggi_baris_pt(sh_dst, r_dst, f["tinggi"])
        k.sembunyi_baris(sh_dst, r_dst, f["sembunyi"])
        n += 1
    if tinggi and celah:
        urut = sorted((r_dst, fm[r_src]["tinggi"]) for r_dst, r_src in pasangan if fm.get(r_src))
        for r in celah:
            atas = [h for rr, h in urut if rr < r]
            if atas and atas[-1]:
                k.tinggi_baris_pt(sh_dst, r, atas[-1])
    return n


def buka(path, mesin=None):
    """mesin: 'excel', 'libre', atau None (otomatis: Excel di Windows bila tersedia, lalu LibreOffice)."""
    urutan = [mesin] if mesin else (["excel", "libre"] if IS_WIN else ["libre"])
    galat = []
    for m in urutan:
        try:
            return (KantorExcel if m == "excel" else KantorLibre)(path)
        except Exception as e:  # noqa: BLE001
            galat.append(f"{m}: {e}")
    raise GagalKantor("Tidak bisa membuka Excel maupun LibreOffice untuk mengisi template.\n" + "\n".join(galat))


# ======================================================================= Excel (COM)
class KantorExcel:
    nama = "Microsoft Excel"

    def __init__(self, path):
        import win32com.client as wc
        import win32timezone  # noqa: F401  (dipakai pywin32 saat menulis tanggal ke sel; harus ikut dibundel exe)
        self.xl = wc.DispatchEx("Excel.Application")
        self.xl.Visible = False
        self.xl.DisplayAlerts = False
        self.xl.ScreenUpdating = False
        try:
            self.xl.Calculation = -4135  # manual selama mengisi (lebih cepat)
        except Exception:
            pass
        self.wb = self.xl.Workbooks.Open(os.path.abspath(path), UpdateLinks=0)

    def __enter__(self):
        return self

    def __exit__(self, *a):
        self.tutup()

    def _sh(self, nama):
        return self.wb.Worksheets(nama)

    def sheets(self):
        return [self.wb.Worksheets(i).Name for i in range(1, self.wb.Worksheets.Count + 1)]

    def sisip_baris(self, sh, r, n):
        if n > 0:
            self._sh(sh).Rows(f"{r}:{r + n - 1}").Insert()

    def hapus_baris(self, sh, r, n):
        if n > 0:
            self._sh(sh).Rows(f"{r}:{r + n - 1}").Delete()

    def salin_baris(self, sh_src, r_src, sh_dst, r_dst, n=1):
        self._sh(sh_src).Rows(f"{r_src}:{r_src + n - 1}").Copy(self._sh(sh_dst).Rows(f"{r_dst}:{r_dst + n - 1}"))

    def tampilkan_baris(self, sh, r1, r2):
        self._sh(sh).Rows(f"{r1}:{r2}").Hidden = False

    def sembunyi_baris(self, sh, r, sembunyi=True):
        self._sh(sh).Rows(r).Hidden = bool(sembunyi)

    def tinggi_baris_pt(self, sh, r, pt):
        self._sh(sh).Rows(r).RowHeight = pt

    def format_sel(self, sh, r, c, tebal=None, miring=None, garis=None, rata=None, indent=None):
        """Font tebal / miring / garis bawah, rata ('kiri' | 'tengah' | 'kanan' | 'umum') & indent (level)."""
        cell = self._sh(sh).Cells(r, c)
        if tebal is not None:
            cell.Font.Bold = bool(tebal)
        if miring is not None:
            cell.Font.Italic = bool(miring)
        if garis is not None:
            cell.Font.Underline = 2 if garis else -4142
        if rata:
            cell.HorizontalAlignment = {"kiri": -4131, "tengah": -4108, "kanan": -4152, "umum": 1}[rata]
        if indent is not None:
            try:
                cell.IndentLevel = int(indent)
            except Exception:  # noqa: BLE001  (indent hanya untuk rata kiri/kanan)
                pass

    def salin_blok(self, sh_src, r1, c1, r2, c2, sh_dst, r_dst, c_dst):
        """Salin blok sel (isi, format, gambar di dalamnya) ke sheet/posisi lain; tinggi baris ikut."""
        a, b = self._sh(sh_src), self._sh(sh_dst)
        a.Range(a.Cells(r1, c1), a.Cells(r2, c2)).Copy(b.Cells(r_dst, c_dst))
        for i in range(r2 - r1 + 1):
            b.Rows(r_dst + i).RowHeight = a.Rows(r1 + i).RowHeight

    def salin_lebar_kolom(self, sh_src, c1, c2, sh_dst, c_dst):
        a, b = self._sh(sh_src), self._sh(sh_dst)
        for i in range(c2 - c1 + 1):
            b.Columns(c_dst + i).ColumnWidth = a.Columns(c1 + i).ColumnWidth

    def baris_terakhir(self, sh):
        ws = self._sh(sh)
        return ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1

    def kolom_terakhir(self, sh):
        ws = self._sh(sh)
        return ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1

    def nama_rujukan(self):
        """{nama range tingkat workbook: rujukan sel/rentang} untuk nama yang menunjuk sel biasa."""
        hasil = {}
        for i in range(1, self.wb.Names.Count + 1):
            try:
                n = self.wb.Names(i)
                nm, ref = n.Name, str(n.RefersTo)
            except Exception:  # noqa: BLE001
                continue
            if "!" in nm:  # nama tingkat sheet (Print_Area, dll.)
                continue
            if re.fullmatch(r"=(?:'[^']+'|[^'!=]+)!\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?", ref):
                hasil[nm] = ref[1:]
        return hasil

    def tulis_rumus_asli(self, sh, r, c, f):
        self._sh(sh).Cells(r, c).Formula = f

    def hapus_semua_nama(self):
        for i in range(self.wb.Names.Count, 0, -1):
            try:
                n = self.wb.Names(i)
                if "!" not in n.Name:
                    n.Delete()
            except Exception:  # noqa: BLE001
                pass

    def pemisah_halaman(self, sh, rows):
        """Halaman baru dimulai di tiap baris dalam `rows` (pemisah lama dihapus)."""
        ws = self._sh(sh)
        ws.ResetAllPageBreaks()
        for r in rows:
            if r > 1:
                ws.HPageBreaks.Add(Before=ws.Cells(r, 1))

    def skala_muat(self, sh, lebar, tinggi):
        """Skala cetak (%) supaya isi selebar `lebar` x setinggi `tinggi` (point) pas 1 halaman."""
        ps = self._sh(sh).PageSetup
        kertas = {9: (595.3, 841.9), 8: (841.9, 1190.6), 1: (612, 792), 5: (612, 1008), 14: (612, 936)}
        w, h = kertas.get(ps.PaperSize, (595.3, 841.9))
        if ps.Orientation == 2:
            w, h = h, w
        w -= ps.LeftMargin + ps.RightMargin
        h -= ps.TopMargin + ps.BottomMargin + ps.HeaderMargin + ps.FooterMargin
        pct = int(max(10, min(400, min(w / lebar, h / tinggi if tinggi else 9) * 100 * 0.97)))
        ps.Zoom = pct
        return pct

    def muat_halaman(self, sh, lebar, tinggi):
        """Skala cetak: muat `lebar` halaman ke kanan x `tinggi` halaman ke bawah (0 = bebas)."""
        ps = self._sh(sh).PageSetup
        ps.Zoom = False
        ps.FitToPagesWide = lebar or False
        ps.FitToPagesTall = tinggi or False

    def pemisah_kolom(self, sh, cols):
        """Halaman baru (ke kanan) dimulai di tiap kolom dalam `cols`."""
        ws = self._sh(sh)
        for i in range(ws.VPageBreaks.Count, 0, -1):
            try:
                ws.VPageBreaks(i).Delete()
            except Exception:
                pass
        for c in cols:
            ws.VPageBreaks.Add(Before=ws.Cells(1, c))

    def area_cetak(self, sh, r1, c1, r2, c2):
        ws = self._sh(sh)
        ws.PageSetup.PrintArea = ws.Range(ws.Cells(r1, c1), ws.Cells(r2, c2)).Address

    def area_cetak_banyak(self, sh, daftar):
        """Beberapa area cetak [(r1, c1, r2, c2)], dicetak berurutan."""
        ws = self._sh(sh)
        ws.PageSetup.PrintArea = ",".join(ws.Range(ws.Cells(a, b), ws.Cells(c, d)).Address for a, b, c, d in daftar)

    def ganti_nama_sheet(self, lama, baru):
        self._sh(lama).Name = baru

    def pindah_sheet(self, nama, sebelum):
        self._sh(nama).Move(Before=self._sh(sebelum))

    def _salin_ke(self, src, sebelum=None):
        """Salin sheet `src` (dari workbook mana pun) ke workbook ini, sebelum sheet `sebelum` atau di akhir.
        Hanya Copy(Before=...) yang dipakai: lewat otomasi, Copy(After=...) bisa diabaikan Excel sehingga sheet
        tersalin ke workbook baru. Kembalikan nama sheet salinan (dikenali dari daftar sheet)."""
        awal = self.sheets()
        n_wb = self.xl.Workbooks.Count
        target = self._sh(sebelum) if sebelum else self.wb.Worksheets(self.wb.Worksheets.Count)
        src.Copy(Before=target)
        baru = [x for x in self.sheets() if x not in awal]
        jaga = {self.wb.FullName, src.Parent.FullName}
        while self.xl.Workbooks.Count > n_wb:  # salinan nyasar ke workbook baru: tutup tanpa simpan
            wb_x = self.xl.Workbooks(self.xl.Workbooks.Count)
            if wb_x.FullName in jaga:
                break
            wb_x.Close(False)
        if not baru:
            raise GagalKantor(f"Excel tidak menyalin sheet '{src.Name}' ke file tujuan (sheet: {self.sheets()})")
        if not sebelum:  # sheet terakhir dipindah ke depan salinan -> salinan jadi sheet terakhir
            target.Move(Before=self.wb.Worksheets(baru[0]))
        return baru[0]

    def salin_sheet(self, sumber, baru, sesudah=None):
        """Duplikat sheet (isi, format, gambar, pengaturan halaman) dengan nama baru, sesudah `sesudah`/`sumber`."""
        semua = self.sheets()
        i = semua.index(sesudah or sumber)
        nm = self._salin_ke(self._sh(sumber), semua[i + 1] if i + 1 < len(semua) else None)
        self.wb.Worksheets(nm).Name = baru

    def posisi_baris(self, sh, r):
        return self._sh(sh).Rows(r).Top

    def atur_tinggi_baris(self, sh, r, h):
        self._sh(sh).Rows(r).RowHeight = h

    def pindah_bentuk(self, sh, nama, x=None, y=None):
        s_ = self._sh(sh).Shapes.Item(nama)
        if x is not None:
            s_.Left = x
        if y is not None:
            s_.Top = y

    def atur_tinggi_bentuk(self, sh, nama, tinggi):
        self._sh(sh).Shapes.Item(nama).Height = max(1, tinggi)

    def tampilkan_kolom(self, sh, c1, c2, lebar_dari=None):
        """Munculkan kolom c1..c2; lebar disamakan dengan kolom `lebar_dari` bila diisi."""
        kol = self._kolom(sh, c1, c2 - c1 + 1)
        kol.Hidden = False
        if lebar_dari:
            kol.ColumnWidth = self._kolom(sh, lebar_dari, 1).ColumnWidth

    def _kolom(self, sh, c, n):
        ws = self._sh(sh)
        return ws.Range(ws.Cells(1, c), ws.Cells(1, c + n - 1)).EntireColumn

    def sisip_kolom(self, sh, c, n):
        if n > 0:
            self._kolom(sh, c, n).Insert()

    def gabung_sel(self, sh, r1, c1, r2, c2, gabung=True):
        ws = self._sh(sh)
        rng = ws.Range(ws.Cells(r1, c1), ws.Cells(r2, c2))
        if gabung:
            rng.MergeCells = True
        else:
            rng.UnMerge()

    def hapus_kolom(self, sh, c, n):
        if n > 0:
            self._kolom(sh, c, n).Delete()

    def salin_kolom(self, sh, c_src, c_dst, n=1, r1=None, r2=None):
        """Salin isi & format kolom c_src (baris r1..r2, kosong = seluruh kolom) ke n kolom mulai c_dst."""
        ws = self._sh(sh)
        lebar = self._kolom(sh, c_src, 1).ColumnWidth
        for i in range(n):
            if r1:
                ws.Range(ws.Cells(r1, c_src), ws.Cells(r2, c_src)).Copy(ws.Cells(r1, c_dst + i))
            else:
                self._kolom(sh, c_src, 1).Copy(self._kolom(sh, c_dst + i, 1))
            self._kolom(sh, c_dst + i, 1).ColumnWidth = lebar

    def posisi_kolom(self, sh, c):
        """Tepi kiri kolom c (point)."""
        return self._sh(sh).Cells(1, c).Left

    def bentuk(self, sh, nama):
        """(kiri, atas, lebar, tinggi) objek (point)."""
        s_ = self._sh(sh).Shapes.Item(nama)
        return s_.Left, s_.Top, s_.Width, s_.Height

    def atur_lebar_bentuk(self, sh, nama, lebar):
        self._sh(sh).Shapes.Item(nama).Width = max(10, lebar)

    def seri_grafik(self, sh, nama, baris_lama, r, c1, c2):
        """Grafik `nama`: seri yang nilainya di baris `baris_lama` diganti ke baris r kolom c1..c2. -> True bila ada."""
        ws = self._sh(sh)
        ch = ws.ChartObjects(nama).Chart
        for i in range(1, ch.SeriesCollection().Count + 1):
            s_ = ch.SeriesCollection(i)
            if re.search(rf"\$?[A-Z]+\${baris_lama}\b", str(s_.Formula)):
                s_.Values = ws.Range(ws.Cells(r, c1), ws.Cells(r, c2))
                return True
        return False

    def lebar_kolom(self, sh, c, lebar):
        self._sh(sh).Columns(c).ColumnWidth = lebar

    def poligon(self, sh, titik, warna_hex, nama=None):
        """Bentuk poligon terisi warna (tanpa garis tepi); titik [(x, y)] dalam satuan posisi_kolom/baris (point)."""
        ff = self._sh(sh).Shapes.BuildFreeform(0, float(titik[0][0]), float(titik[0][1]))
        for x, y in titik[1:] + [titik[0]]:
            ff.AddNodes(0, 0, float(x), float(y))
        s_ = ff.ConvertToShape()
        rgb = int(warna_hex[4:6] + warna_hex[2:4] + warna_hex[0:2], 16)  # BGR
        s_.Fill.Visible = -1
        s_.Fill.Solid()
        s_.Fill.ForeColor.RGB = rgb
        s_.Line.Visible = 0
        try:
            s_.Placement = 1  # pindah & ubah ukuran bersama sel
        except Exception:  # noqa: BLE001
            pass
        if nama:
            s_.Name = nama
        return s_.Name

    def hapus_bentuk(self, sh, nama):
        self._sh(sh).Shapes.Item(nama).Delete()

    def gaya_teks(self, sh, r, c, rata=None, ukuran=None, tebal=None, warna_hex=None, datar=False):
        """rata: 'kiri' | 'tengah' | 'kanan'; datar=True: teks mendatar (buang putaran teks warisan template)."""
        cell = self._sh(sh).Cells(r, c)
        if datar:
            cell.Orientation = 0
        if rata:
            cell.HorizontalAlignment = {"kiri": -4131, "tengah": -4108, "kanan": -4152}[rata]
        if ukuran:
            cell.Font.Size = ukuran
        if tebal is not None:
            cell.Font.Bold = bool(tebal)
        if warna_hex:
            cell.Font.Color = int(warna_hex[4:6] + warna_hex[2:4] + warna_hex[0:2], 16)

    def baca_rumus_blok(self, sh, r1, c1, r2, c2):
        ws = self._sh(sh)
        v = ws.Range(ws.Cells(r1, c1), ws.Cells(r2, c2)).Formula
        if not isinstance(v, tuple):
            v = ((v,),)
        return [list(x) for x in v]

    def tulis(self, sh, r, c, v):
        cell = self._sh(sh).Cells(r, c)
        if v is None:
            _kosongkan_sel(cell)
        elif isinstance(v, str) and v.startswith("="):
            cell.Formula = v
        elif isinstance(v, (dt.datetime, dt.date)):
            # pywin32 mengubah datetime lewat zona waktu (WITA: 17/11 00:00 -> 16/11 16:00): tulis serial Excel
            cell.Value = _serial(v)
            if str(cell.NumberFormat) in ("General", "Umum"):
                cell.NumberFormat = "dd mmmm yyyy"
        else:
            cell.Value = v

    def sisip_gambar(self, sh, path, r1, c1, r2, c2, tepi=3):
        """Gambar di tengah kotak sel r1:c1..r2:c2, rasio dipertahankan (muat di dalam kotak)."""
        ws = self._sh(sh)
        a, b = ws.Cells(r1, c1), ws.Cells(r2 + 1, c2 + 1)
        x0, y0, x1, y1 = a.Left, a.Top, b.Left, b.Top
        w, h = _muat(path, x1 - x0 - 2 * tepi, y1 - y0 - 2 * tepi)
        s = ws.Shapes.AddPicture(os.path.abspath(path), False, True, x0 + (x1 - x0 - w) / 2, y0 + (y1 - y0 - h) / 2,
                                 w, h)
        try:
            s.Placement = 2  # ikut pindah bersama sel
        except Exception:
            pass
        return s.Name

    def bungkus(self, sh, r, c):
        self._sh(sh).Cells(r, c).MergeArea.WrapText = True

    def baca(self, sh, r, c):
        return self._sh(sh).Cells(r, c).Value

    def baca_blok(self, sh, r1, c1, r2, c2):
        v = self._sh(sh).Range(self._sh(sh).Cells(r1, c1), self._sh(sh).Cells(r2, c2)).Value
        if not isinstance(v, tuple):
            v = ((v,),)
        return [list(x) for x in v]

    def tulis_baris(self, sh, r, c1, nilai):
        """Tulis nilai/rumus berurutan mulai kolom c1 (None = kosongkan)."""
        rng = self._sh(sh).Range(self._sh(sh).Cells(r, c1), self._sh(sh).Cells(r, c1 + len(nilai) - 1))
        rng.Formula = [["" if v is None else _serial(v) if isinstance(v, (dt.datetime, dt.date)) else v
                        for v in nilai]]  # tanggal sebagai serial: tanpa geser zona waktu pywin32

    def kosongkan(self, sh, r1, c1, r2, c2):
        ws = self._sh(sh)
        rng = ws.Range(ws.Cells(r1, c1), ws.Cells(r2, c2))
        try:
            rng.ClearContents()
        except Exception:  # blok memotong sel gabungan: kosongkan per sel
            for cell in rng.Cells:
                if cell.Formula not in ("", None):
                    _kosongkan_sel(cell)

    def rumus(self, sh, r, c):
        return self._sh(sh).Cells(r, c).Formula

    def warnai(self, sh, r, c1, c2, rgb_hex):
        rgb = int(rgb_hex[4:6] + rgb_hex[2:4] + rgb_hex[0:2], 16)  # BGR
        self._sh(sh).Range(self._sh(sh).Cells(r, c1), self._sh(sh).Cells(r, c2)).Interior.Color = rgb

    def muat_lebar(self, sh):
        """Cetak: muat 1 halaman selebar kertas (tinggi bebas)."""
        ps = self._sh(sh).PageSetup
        ps.Zoom = False
        ps.FitToPagesWide = 1
        ps.FitToPagesTall = False

    def tambah_sheet(self, nama, sebelum=None):
        ws = self.wb.Worksheets.Add(Before=self._sh(sebelum)) if sebelum else \
            self.wb.Worksheets.Add(After=self.wb.Worksheets(self.wb.Worksheets.Count))
        ws.Name = nama

    def hapus_sheet(self, nama):
        self._sh(nama).Delete()

    def impor_sheet(self, path, nama_src, nama_dst, sebelum=None):
        wb2 = self.xl.Workbooks.Open(os.path.abspath(path), UpdateLinks=0, ReadOnly=True)
        try:
            src = wb2.Worksheets(nama_src)
            ws = self.wb.Worksheets(self._salin_ke(src, sebelum))
            ws.Name = nama_dst
            ws.Visible = -1
        finally:
            wb2.Close(False)
        links = self.wb.LinkSources(1) or ()
        for ln in links:  # rujukan ke file RAB asli -> nilai
            try:
                self.wb.BreakLink(ln, 1)
            except Exception:
                pass

    def impor_banyak(self, path, nama):
        """Salin sheet dari workbook lain SATU per SATU (lewat _salin_ke: Copy(Before=...), dikenali dari daftar
        sheet), lalu diberi nama semula."""
        wb2 = self.xl.Workbooks.Open(os.path.abspath(path), UpdateLinks=0, ReadOnly=True)
        n_wb = self.xl.Workbooks.Count
        try:
            for nm in nama:
                src = wb2.Worksheets(nm)
                src.Visible = -1
                baru = self._salin_ke(src)
                if baru != nm:
                    self.wb.Worksheets(baru).Name = nm
            while self.xl.Workbooks.Count > n_wb:  # workbook liar lain (bila ada): tutup tanpa simpan
                wb_x = self.xl.Workbooks(self.xl.Workbooks.Count)
                if wb_x.FullName in (self.wb.FullName, wb2.FullName):
                    break
                wb_x.Close(False)
        finally:
            wb2.Close(False)
        sumber = os.path.normcase(os.path.abspath(path))
        for ln in self.wb.LinkSources(1) or ():
            # rujukan ke Database / sheet file sementara -> sheet bernama sama di workbook ini (link tetap hidup)
            if os.path.normcase(os.path.abspath(str(ln))) == sumber:
                try:
                    self.wb.ChangeLink(ln, self.wb.FullName, 1)
                    continue
                except Exception:
                    pass
            try:
                self.wb.BreakLink(ln, 1)
            except Exception:
                pass

    def nama_bentuk(self, sh):
        shp = self._sh(sh).Shapes
        return [shp.Item(i).Name for i in range(1, shp.Count + 1)]

    def hapus_bentuk_kecuali(self, sh, nama):
        """Hapus objek gambar/bentuk yang tidak ada di daftar nama (mis. salinan ikut tersalin bersama baris)."""
        shp = self._sh(sh).Shapes
        buang = [shp.Item(i).Name for i in range(1, shp.Count + 1) if shp.Item(i).Name not in nama]
        for nm in buang:
            shp.Item(nm).Delete()
        return len(buang)

    def gambar(self, sh):
        """[(indeks, kiri, atas, lebar, tinggi)] dalam point."""
        hasil = []
        shp = self._sh(sh).Shapes
        for i in range(1, shp.Count + 1):
            s = shp.Item(i)
            if s.Type in (13, 11):  # msoPicture / msoLinkedPicture
                hasil.append((i, s.Left, s.Top, s.Width, s.Height))
        return hasil

    def ganti_gambar(self, sh, cocok, path_baru):
        """cocok(lebar, tinggi) -> bool (point). path_baru None = hapus gambar."""
        shp = self._sh(sh).Shapes
        target = []
        for i in range(1, shp.Count + 1):
            s = shp.Item(i)
            if s.Type in (13, 11) and cocok(s.Width, s.Height):
                target.append(s.Name)
        for nm in target:
            s = shp.Item(nm)
            kiri, atas, lebar, tinggi = s.Left, s.Top, s.Width, s.Height
            s.Delete()
            if path_baru:
                shp.AddPicture(os.path.abspath(path_baru), False, True, kiri, atas, lebar, tinggi)
        return len(target)

    def hitung(self):
        try:
            self.xl.Calculation = -4105
        except Exception:
            pass
        self.xl.CalculateFull()

    def simpan(self, path):
        self.hitung()
        path = os.path.abspath(path)
        if os.path.normcase(path) == os.path.normcase(os.path.abspath(self.wb.FullName)):
            self.wb.Save()
            return
        if os.path.exists(path):
            os.remove(path)
        self.wb.SaveAs(path, FileFormat=51)

    def tutup(self):
        try:
            self.wb.Close(False)
        except Exception:
            pass
        try:
            self.xl.Quit()
        except Exception:
            pass


# ======================================================================= LibreOffice (UNO)
def _cari_soffice():
    for p in ("soffice", "libreoffice"):
        if shutil.which(p):
            return shutil.which(p)
    for p in (r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        if os.path.exists(p):
            return p
    return None


RE_SHEETREF = re.compile(r"(?:'((?:[^']|'')+)'|([A-Za-z_][A-Za-z0-9_\.]*))!(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)")


def ke_uno(f):
    """Rumus sintaks Excel -> sintaks API LibreOffice ('S'!A1 -> $'S'.A1, koma -> titik koma di luar teks)."""
    teks = []
    # pisahkan teks dalam kutip ganda agar tidak diubah
    potong = re.split(r'("(?:[^"]|"")*")', f)
    for k, bag in enumerate(potong):
        if k % 2 == 1:
            teks.append(bag)
            continue

        def ganti(m):
            nama = m.group(1) if m.group(1) is not None else m.group(2)
            ref = m.group(3)
            if ":" in ref:
                a, b = ref.split(":")
                return f"$'{nama}'.{a}:{b}"
            return f"$'{nama}'.{ref}"
        bag = RE_SHEETREF.sub(ganti, bag)
        bag = bag.replace(",", ";")
        teks.append(bag)
    return "".join(teks)


class KantorLibre:
    nama = "LibreOffice"

    def __init__(self, path):
        exe = _cari_soffice()
        if not exe:
            raise GagalKantor("LibreOffice (soffice) tidak ditemukan")
        self._profil = tempfile.mkdtemp(prefix="lo_kantor_")
        port = 2100 + (os.getpid() % 500)
        self.proc = subprocess.Popen(
            [exe, "--headless", "--invisible", "--nologo", "--norestore", "--nodefault",
             f"--accept=socket,host=127.0.0.1,port={port};urp;",
             "-env:UserInstallation=" + _url(self._profil)],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        import uno as _uno
        ctx = _uno.getComponentContext()
        res = ctx.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", ctx)
        rc = None
        for _ in range(120):
            try:
                rc = res.resolve(f"uno:socket,host=127.0.0.1,port={port};urp;StarOffice.ComponentContext")
                break
            except Exception:
                time.sleep(0.5)
        if rc is None:
            self.proc.kill()
            raise GagalKantor("LibreOffice tidak merespons")
        self.ctx = rc
        self.desk = rc.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", rc)
        self.doc = self._load(path)
        if self.doc is None:
            self.tutup()
            raise GagalKantor(f"Gagal membuka {path}")
        try:  # jangan hitung ulang setiap sel diubah (sangat lambat untuk workbook besar)
            self.doc.enableAutomaticCalculation(False)
            self.doc.lockControllers()
            self.doc.addActionLock()
        except Exception:
            pass
        self._lain = []

    def _pv(self, n, v):
        from com.sun.star.beans import PropertyValue
        p = PropertyValue()
        p.Name, p.Value = n, v
        return p

    def _load(self, path):
        kunci = os.path.join(os.path.dirname(os.path.abspath(path)), ".~lock." + os.path.basename(path) + "#")
        if os.path.exists(kunci):  # sisa proses yang terhenti
            try:
                os.remove(kunci)
            except OSError:
                pass
        return self.desk.loadComponentFromURL(_url(os.path.abspath(path)), "_blank", 0,
                                              (self._pv("Hidden", True), self._pv("UpdateDocMode", 0),
                                               self._pv("MacroExecutionMode", 0)))

    def __enter__(self):
        return self

    def __exit__(self, *a):
        self.tutup()

    def _sh(self, nama):
        return self.doc.Sheets.getByName(nama)

    def sheets(self):
        return list(self.doc.Sheets.ElementNames)

    def sisip_baris(self, sh, r, n):
        if n > 0:
            self._sh(sh).Rows.insertByIndex(r - 1, n)

    def hapus_baris(self, sh, r, n):
        if n > 0:
            self._sh(sh).Rows.removeByIndex(r - 1, n)

    def tampilkan_baris(self, sh, r1, r2):
        rows = self._sh(sh).getCellRangeByPosition(0, r1 - 1, 0, r2 - 1).Rows
        rows.IsVisible = True

    def sembunyi_baris(self, sh, r, sembunyi=True):
        self._sh(sh).Rows.getByIndex(r - 1).IsVisible = not sembunyi

    def tinggi_baris_pt(self, sh, r, pt):
        self._sh(sh).Rows.getByIndex(r - 1).Height = int(round(pt * 35.278))  # 1 pt = 0,35278 mm

    def format_sel(self, sh, r, c, tebal=None, miring=None, garis=None, rata=None, indent=None):
        import uno
        cell = self._sh(sh).getCellByPosition(c - 1, r - 1)
        if tebal is not None:
            cell.CharWeight = 150.0 if tebal else 100.0
        if miring is not None:
            cell.CharPosture = uno.Enum("com.sun.star.awt.FontSlant", "ITALIC" if miring else "NONE")
        if garis is not None:
            cell.CharUnderline = 1 if garis else 0
        if rata:
            cell.HoriJustify = uno.Enum("com.sun.star.table.CellHoriJustify",
                                        {"kiri": "LEFT", "tengah": "CENTER", "kanan": "RIGHT",
                                         "umum": "STANDARD"}[rata])
        if indent is not None:
            cell.ParaIndent = int(indent) * 318  # 1 level indent Excel ~ 3,2 mm

    def salin_blok(self, sh_src, r1, c1, r2, c2, sh_dst, r_dst, c_dst):
        """Salin blok sel (isi, format, gambar yang menempel di dalamnya) ke sheet/posisi lain; tinggi baris ikut."""
        a, b = self._sh(sh_src), self._sh(sh_dst)
        src = a.getCellRangeByPosition(c1 - 1, r1 - 1, c2 - 1, r2 - 1).getRangeAddress()
        b.copyRange(b.getCellByPosition(c_dst - 1, r_dst - 1).getCellAddress(), src)
        for i in range(r2 - r1 + 1):
            b.Rows.getByIndex(r_dst - 1 + i).Height = a.Rows.getByIndex(r1 - 1 + i).Height
        if sh_src != sh_dst:  # copyRange antar-sheet tidak membawa gambar: salin gambar di dalam blok manual
            self._tanpa_kunci(lambda: self._salin_gambar(a, b, r1, c1, r2, c2, r_dst, c_dst))

    def _salin_gambar(self, a, b, r1, c1, r2, c2, r_dst, c_dst):
        p0 = a.getCellByPosition(c1 - 1, r1 - 1).Position
        p1 = a.getCellByPosition(c2, r2)  # sel sesudah blok (kanan-bawah)
        x1, y1 = p1.Position.X, p1.Position.Y
        q0 = b.getCellByPosition(c_dst - 1, r_dst - 1).Position
        dp_a, dp_b = a.DrawPage, b.DrawPage
        for i in range(dp_a.Count):
            s_ = dp_a.getByIndex(i)
            if s_.ShapeType != "com.sun.star.drawing.GraphicObjectShape":
                continue
            pos = s_.Position
            if not (p0.X <= pos.X < x1 and p0.Y <= pos.Y < y1):
                continue
            g = self.doc.createInstance("com.sun.star.drawing.GraphicObjectShape")
            dp_b.add(g)
            g.Graphic = s_.Graphic
            g.Size = s_.Size
            p = s_.Position
            p.X, p.Y = q0.X + pos.X - p0.X, q0.Y + pos.Y - p0.Y
            g.Position = p
            try:
                g.Name = s_.Name + "_" + str(r_dst)
            except Exception:
                pass

    def salin_lebar_kolom(self, sh_src, c1, c2, sh_dst, c_dst):
        a, b = self._sh(sh_src), self._sh(sh_dst)
        for i in range(c2 - c1 + 1):
            b.Columns.getByIndex(c_dst - 1 + i).Width = a.Columns.getByIndex(c1 - 1 + i).Width

    def baris_terakhir(self, sh):
        cur = self._sh(sh).createCursor()
        cur.gotoEndOfUsedArea(False)
        return cur.getRangeAddress().EndRow + 1

    def kolom_terakhir(self, sh):
        cur = self._sh(sh).createCursor()
        cur.gotoEndOfUsedArea(False)
        return cur.getRangeAddress().EndColumn + 1

    def nama_rujukan(self):
        hasil = {}
        nr = self.doc.NamedRanges
        for nm in list(nr.ElementNames):
            isi = nr.getByName(nm).getContent()
            m = re.fullmatch(r"\$?('?)([^'.]+)\1\.(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)", isi)
            if m:
                hasil[nm] = isi if isi.startswith("$") else "$" + isi  # sintaks rumus LibreOffice ($Database.$C$4)
        return hasil

    def tulis_rumus_asli(self, sh, r, c, f):
        """Tulis rumus dalam sintaks mesin ini sendiri (hasil baca_rumus_blok), tanpa konversi."""
        self._sh(sh).getCellByPosition(c - 1, r - 1).setFormula(f)

    def hapus_semua_nama(self):
        nr = self.doc.NamedRanges
        for nm in list(nr.ElementNames):
            try:
                nr.removeByName(nm)
            except Exception:  # noqa: BLE001
                pass

    def pemisah_halaman(self, sh, rows):
        """Halaman baru dimulai di tiap baris dalam `rows` (pemisah manual lama dihapus)."""
        ws = self._sh(sh)
        ws.removeAllManualPageBreaks()
        for r in rows:
            if r > 1:
                ws.Rows.getByIndex(r - 1).IsStartOfNewPage = True

    def skala_muat(self, sh, lebar, tinggi):
        """Skala cetak (%) supaya isi selebar `lebar` x setinggi `tinggi` (1/100 mm) pas 1 halaman."""
        g = self.doc.StyleFamilies.getByName("PageStyles").getByName(self._sh(sh).PageStyle)
        w = g.Width - g.LeftMargin - g.RightMargin
        h = g.Height - g.TopMargin - g.BottomMargin
        if g.HeaderIsOn:
            h -= g.HeaderHeight
        if g.FooterIsOn:
            h -= g.FooterHeight
        pct = int(max(10, min(400, min(w / lebar, h / tinggi if tinggi else 9) * 100 * 0.97)))
        g.ScaleToPages = 0
        g.ScaleToPagesX = 0
        g.ScaleToPagesY = 0
        g.PageScale = pct
        return pct

    def muat_halaman(self, sh, lebar, tinggi):
        """Skala cetak: muat `lebar` halaman ke kanan x `tinggi` halaman ke bawah (0 = bebas)."""
        gaya = self.doc.StyleFamilies.getByName("PageStyles").getByName(self._sh(sh).PageStyle)
        gaya.ScaleToPagesX = lebar
        gaya.ScaleToPagesY = tinggi

    def pemisah_kolom(self, sh, cols):
        """Halaman baru (ke kanan) dimulai di tiap kolom dalam `cols` (pemisah kolom manual lama dihapus)."""
        kol = self._sh(sh).Columns
        for i in range(min(kol.Count, 300)):
            c = kol.getByIndex(i)
            if c.IsStartOfNewPage:
                c.IsStartOfNewPage = False
        for c in cols:
            kol.getByIndex(c - 1).IsStartOfNewPage = True

    def area_cetak(self, sh, r1, c1, r2, c2):
        from com.sun.star.table import CellRangeAddress
        a = CellRangeAddress()
        a.Sheet = self.sheets().index(sh)
        a.StartColumn, a.StartRow, a.EndColumn, a.EndRow = c1 - 1, r1 - 1, c2 - 1, r2 - 1
        ws = self._sh(sh)
        try:  # nama lokal _xlnm.Print_Area warisan file menimpa area cetak baru saat disimpan ke .xlsx
            for nm in list(ws.NamedRanges.ElementNames):
                if nm.startswith("_xlnm.Print_Area"):
                    ws.NamedRanges.removeByName(nm)
        except Exception:
            pass
        ws.setPrintAreas((a,))

    def area_cetak_banyak(self, sh, daftar):
        from com.sun.star.table import CellRangeAddress
        alamat = []
        for r1, c1, r2, c2 in daftar:
            a = CellRangeAddress()
            a.Sheet = self.sheets().index(sh)
            a.StartColumn, a.StartRow, a.EndColumn, a.EndRow = c1 - 1, r1 - 1, c2 - 1, r2 - 1
            alamat.append(a)
        ws = self._sh(sh)
        try:
            for nm in list(ws.NamedRanges.ElementNames):
                if nm.startswith("_xlnm.Print_Area"):
                    ws.NamedRanges.removeByName(nm)
        except Exception:
            pass
        ws.setPrintAreas(tuple(alamat))

    def ganti_nama_sheet(self, lama, baru):
        self._sh(lama).Name = baru

    def pindah_sheet(self, nama, sebelum):
        self.doc.Sheets.moveByName(nama, self.sheets().index(sebelum))

    def salin_sheet(self, sumber, baru, sesudah=None):
        """Duplikat sheet (isi, format, gambar, pengaturan halaman) dengan nama baru."""
        idx = self.sheets().index(sesudah or sumber) + 1
        self.doc.Sheets.copyByName(sumber, baru, idx)

    def posisi_baris(self, sh, r):
        return self._tanpa_kunci(lambda: self._sh(sh).getCellByPosition(0, r - 1).Position.Y)

    def atur_tinggi_baris(self, sh, r, h):
        self._sh(sh).Rows.getByIndex(r - 1).Height = int(h)

    def pindah_bentuk(self, sh, nama, x=None, y=None):
        def pindah():
            s_ = self._bentuk(sh, nama)
            p = s_.Position
            if x is not None:
                p.X = int(x)
            if y is not None:
                p.Y = int(y)
            s_.Position = p
        self._tanpa_kunci(pindah)

    def atur_tinggi_bentuk(self, sh, nama, tinggi):
        def atur():
            s_ = self._bentuk(sh, nama)
            z = s_.Size
            z.Height = max(10, int(tinggi))
            s_.Size = z
        self._tanpa_kunci(atur)

    def tampilkan_kolom(self, sh, c1, c2, lebar_dari=None):
        cols = self._sh(sh).Columns
        lebar = cols.getByIndex(lebar_dari - 1).Width if lebar_dari else None
        for c in range(c1, c2 + 1):
            col = cols.getByIndex(c - 1)
            col.IsVisible = True
            if lebar:
                col.Width = lebar

    def sisip_kolom(self, sh, c, n):
        if n > 0:
            self._sh(sh).Columns.insertByIndex(c - 1, n)

    def gabung_sel(self, sh, r1, c1, r2, c2, gabung=True):
        self._sh(sh).getCellRangeByPosition(c1 - 1, r1 - 1, c2 - 1, r2 - 1).merge(bool(gabung))

    def hapus_kolom(self, sh, c, n):
        if n > 0:
            self._sh(sh).Columns.removeByIndex(c - 1, n)

    def salin_kolom(self, sh, c_src, c_dst, n=1, r1=None, r2=None):
        """Salin isi & format kolom c_src (baris r1..r2, kosong = seluruh kolom) ke n kolom mulai c_dst."""
        ws = self._sh(sh)
        a, b = (r1 - 1, r2 - 1) if r1 else (0, 1048575)
        src = ws.getCellRangeByPosition(c_src - 1, a, c_src - 1, b).getRangeAddress()
        lebar = ws.Columns.getByIndex(c_src - 1).Width
        for i in range(n):
            ws.copyRange(ws.getCellByPosition(c_dst - 1 + i, a).getCellAddress(), src)
            ws.Columns.getByIndex(c_dst - 1 + i).Width = lebar

    def posisi_kolom(self, sh, c):
        """Tepi kiri kolom c (1/100 mm; kolom tersembunyi berlebar 0)."""
        return self._tanpa_kunci(lambda: self._sh(sh).getCellByPosition(c - 1, 0).Position.X)

    def _bentuk(self, sh, nama):
        dp = self._sh(sh).DrawPage
        return next(dp.getByIndex(i) for i in range(dp.Count) if dp.getByIndex(i).Name == nama)

    def _tanpa_kunci(self, fungsi):
        """Selama dokumen dikunci (lockControllers/addActionLock, demi kecepatan) posisi objek belum dihitung
        dan ukuran grafik tidak bisa diubah: lepas kunci sebentar."""
        n_aksi = n_ktrl = 0
        while self.doc.isActionLocked():
            self.doc.removeActionLock()
            n_aksi += 1
        while self.doc.hasControllersLocked():
            self.doc.unlockControllers()
            n_ktrl += 1
        try:
            return fungsi()
        finally:
            for _ in range(n_ktrl):
                self.doc.lockControllers()
            for _ in range(n_aksi):
                self.doc.addActionLock()

    def seri_grafik(self, sh, nama, baris_lama, r, c1, c2):
        """Grafik `nama`: seri yang nilainya di baris `baris_lama` diganti ke baris r kolom c1..c2."""
        from openpyxl.utils import get_column_letter as L
        model = self._bentuk(sh, nama).Model
        prov = model.getDataProvider()
        rep_baru = f"$'{sh}'.${L(c1)}${r}:${L(c2)}${r}"
        for ks in model.getFirstDiagram().getCoordinateSystems():
            for ct in ks.getChartTypes():
                for seri in ct.getDataSeries():
                    for ls in seri.getDataSequences():
                        v = ls.getValues()
                        if v.Role == "values-y" and re.search(rf"\${baris_lama}(\b|$)",
                                                               v.getSourceRangeRepresentation()):
                            baru = prov.createDataSequenceByRangeRepresentation(rep_baru)
                            baru.Role = "values-y"
                            ls.setValues(baru)
                            return True
        return False

    def lebar_kolom(self, sh, c, lebar):
        """Lebar kolom dalam satuan lebar karakter Excel (perkiraan: 1 karakter = 0,19 cm)."""
        self._sh(sh).Columns.getByIndex(c - 1).Width = int(lebar * 190)

    def poligon(self, sh, titik, warna_hex, nama=None):
        """Poligon terisi warna tanpa garis tepi; titik [(x, y)] dalam 1/100 mm (satuan posisi_kolom/baris)."""
        import uno
        ws = self._sh(sh)

        def buat():
            g = self.doc.createInstance("com.sun.star.drawing.PolyPolygonShape")
            ws.DrawPage.add(g)
            pt = tuple(uno.createUnoStruct("com.sun.star.awt.Point", int(x), int(y)) for x, y in titik)
            g.PolyPolygon = (pt,)
            g.FillStyle = uno.Enum("com.sun.star.drawing.FillStyle", "SOLID")
            g.FillColor = int(warna_hex, 16)
            g.LineStyle = uno.Enum("com.sun.star.drawing.LineStyle", "NONE")
            if nama:
                g.Name = nama
            return g.Name
        return self._tanpa_kunci(buat)

    def hapus_bentuk(self, sh, nama):
        self._sh(sh).DrawPage.remove(self._bentuk(sh, nama))

    def gaya_teks(self, sh, r, c, rata=None, ukuran=None, tebal=None, warna_hex=None, datar=False):
        import uno
        cell = self._sh(sh).getCellByPosition(c - 1, r - 1)
        if datar:
            cell.RotateAngle = 0
        if rata:
            cell.HoriJustify = uno.Enum("com.sun.star.table.CellHoriJustify",
                                        {"kiri": "LEFT", "tengah": "CENTER", "kanan": "RIGHT"}[rata])
        if ukuran:
            cell.CharHeight = ukuran
        if tebal is not None:
            cell.CharWeight = 150.0 if tebal else 100.0
        if warna_hex:
            cell.CharColor = int(warna_hex, 16)

    def bentuk(self, sh, nama):
        def baca():
            s_ = self._bentuk(sh, nama)
            return s_.Position.X, s_.Position.Y, s_.Size.Width, s_.Size.Height
        for _ in range(5):  # objek grafik (OLE) dimuat malas: bacaan pertama bisa (0, 0, 100, 100)
            b = self._tanpa_kunci(baca)
            if b[2:] != (100, 100):
                return b
            time.sleep(0.3)
        return b

    def atur_lebar_bentuk(self, sh, nama, lebar):
        def atur():
            s_ = self._bentuk(sh, nama)
            z = s_.Size
            z.Width = max(100, int(lebar))
            s_.Size = z
        self._tanpa_kunci(atur)

    def baca_rumus_blok(self, sh, r1, c1, r2, c2):
        """Rumus (sintaks UNO) / nilai sebagai teks; dipakai untuk tahu sel mana yang berisi rumus."""
        data = self._sh(sh).getCellRangeByPosition(c1 - 1, r1 - 1, c2 - 1, r2 - 1).getFormulaArray()
        return [[(None if v == "" else v) for v in baris] for baris in data]

    def salin_baris(self, sh_src, r_src, sh_dst, r_dst, n=1):
        src = self._sh(sh_src).getCellRangeByName(f"A{r_src}:AMJ{r_src + n - 1}").getRangeAddress()
        dst = self._sh(sh_dst).getCellByPosition(0, r_dst - 1).getCellAddress()
        self._sh(sh_dst).copyRange(dst, src)
        # tinggi baris ikut
        for i in range(n):
            self._sh(sh_dst).Rows.getByIndex(r_dst - 1 + i).Height = \
                self._sh(sh_src).Rows.getByIndex(r_src - 1 + i).Height

    def tulis(self, sh, r, c, v):
        cell = self._sh(sh).getCellByPosition(c - 1, r - 1)
        if v is None:
            cell.clearContents(1 | 2 | 4 | 16)  # VALUE, DATETIME, STRING, FORMULA
        elif isinstance(v, str) and v.startswith("="):
            cell.setFormula(ke_uno(v))
        elif isinstance(v, (int, float)) and not isinstance(v, bool):
            cell.setValue(v)
        elif hasattr(v, "year"):
            import datetime as dt
            serial = (dt.datetime(v.year, v.month, v.day) - dt.datetime(1899, 12, 30)).days
            cell.setValue(serial)
        else:
            cell.setString(str(v))

    def baca(self, sh, r, c):
        cell = self._sh(sh).getCellByPosition(c - 1, r - 1)
        from com.sun.star.table.CellContentType import TEXT, EMPTY
        t = cell.getType()
        if t == EMPTY:
            return None
        if t == TEXT:
            return cell.getString()
        return cell.getValue() if not cell.getFormula().startswith("=") or cell.getError() == 0 else None

    def rumus(self, sh, r, c):
        return self._sh(sh).getCellByPosition(c - 1, r - 1).getFormula()

    def baca_blok(self, sh, r1, c1, r2, c2):
        data = self._sh(sh).getCellRangeByPosition(c1 - 1, r1 - 1, c2 - 1, r2 - 1).getDataArray()
        return [[(None if v == "" else v) for v in baris] for baris in data]

    def tulis_baris(self, sh, r, c1, nilai):
        """Tulis nilai/rumus berurutan mulai kolom c1 (None = kosongkan) dalam satu panggilan."""
        isi = []
        for v in nilai:
            if v is None:
                isi.append("")
            elif isinstance(v, str) and v.startswith("="):
                isi.append(ke_uno(v))
            elif isinstance(v, (int, float)) and not isinstance(v, bool):
                isi.append(repr(float(v)) if not float(v).is_integer() else str(int(v)))
            elif hasattr(v, "year"):
                import datetime as dt
                isi.append(str((dt.datetime(v.year, v.month, v.day) - dt.datetime(1899, 12, 30)).days))
            else:
                t = str(v)
                isi.append("'" + t if _angka(t) or t.startswith("=") else t)
        rng = self._sh(sh).getCellRangeByPosition(c1 - 1, r - 1, c1 - 1 + len(isi) - 1, r - 1)
        rng.setFormulaArray((tuple(isi),))

    def kosongkan(self, sh, r1, c1, r2, c2):
        self._sh(sh).getCellRangeByPosition(c1 - 1, r1 - 1, c2 - 1, r2 - 1).clearContents(1 | 2 | 4 | 16)

    def warnai(self, sh, r, c1, c2, rgb_hex):
        rng = self._sh(sh).getCellRangeByPosition(c1 - 1, r - 1, c2 - 1, r - 1)
        rng.CellBackColor = int(rgb_hex, 16)

    def muat_lebar(self, sh):
        gaya = self.doc.StyleFamilies.getByName("PageStyles").getByName(self._sh(sh).PageStyle)
        gaya.ScaleToPagesX = 1
        gaya.ScaleToPagesY = 0

    def tambah_sheet(self, nama, sebelum=None):
        idx = self.sheets().index(sebelum) if sebelum else len(self.sheets())
        self.doc.Sheets.insertNewByName(nama, idx)

    def hapus_sheet(self, nama):
        self.doc.Sheets.removeByName(nama)

    def impor_banyak(self, path, nama):
        src = self._load(path)
        if src is None:
            raise GagalKantor(f"Gagal membuka {path}")
        try:
            for nm in nama:
                idx = len(self.sheets())
                self.doc.Sheets.importSheet(src, nm, idx)
                baru = self.sheets()[idx]
                if baru != nm:
                    self._sh(baru).Name = nm
                self._sh(nm).IsVisible = True
                self._salin_gaya_halaman(src, nm)
            # nama range sumber (mis. pekerjaan, nospk) yang menunjuk sheet yang ikut disalin
            tujuan_nr = self.doc.NamedRanges
            for i in range(src.NamedRanges.Count):
                nr = src.NamedRanges.getByIndex(i)
                isi = nr.getContent()
                m = re.match(r"^\$?'?([^'.]+)'?\.", isi)
                if m and m.group(1) in nama and not tujuan_nr.hasByName(nr.getName()):
                    try:
                        tujuan_nr.addNewByName(nr.getName(), isi, nr.getReferencePosition(), 0)
                    except Exception:
                        pass
        finally:
            src.close(True)
        for nm in nama:
            self._nilai_rujukan_luar(nm)

    def impor_sheet(self, path, nama_src, nama_dst, sebelum=None):
        src = self._load(path)
        if src is None:
            raise GagalKantor(f"Gagal membuka {path}")
        try:
            idx = self.sheets().index(sebelum) if sebelum else len(self.sheets())
            self.doc.Sheets.importSheet(src, nama_src, idx)
            nm = self.sheets()[idx]
            if nm != nama_dst:
                self._sh(nm).Name = nama_dst
            self._sh(nama_dst).IsVisible = True
            self._salin_gaya_halaman(src, nama_src, nama_dst)
        finally:
            src.close(True)
        self._nilai_rujukan_luar(nama_dst)

    def _salin_gaya_halaman(self, src, nama_src, nama_dst=None):
        """importSheet tidak membawa gaya halaman (kertas, orientasi, muat 1 halaman, margin): salin ke gaya
        halaman baru khusus sheet ini supaya sheet lain di file tujuan tidak ikut berubah."""
        nama_dst = nama_dst or nama_src
        try:
            g_src = src.StyleFamilies.getByName("PageStyles").getByName(src.Sheets.getByName(nama_src).PageStyle)
            gaya = self.doc.StyleFamilies.getByName("PageStyles")
            nama_gaya = "PS " + nama_dst
            if not gaya.hasByName(nama_gaya):
                gaya.insertByName(nama_gaya, self.doc.createInstance("com.sun.star.style.PageStyle"))
            g = gaya.getByName(nama_gaya)
            from com.sun.star.beans.PropertyAttribute import READONLY
            for p_ in g_src.PropertySetInfo.Properties:
                if p_.Attributes & READONLY or p_.Name in ("Name", "DisplayName", "FollowStyle", "IsPhysical",
                                                            "Hidden", "ParentStyle"):
                    continue
                try:
                    g.setPropertyValue(p_.Name, g_src.getPropertyValue(p_.Name))
                except Exception:
                    pass
            self._sh(nama_dst).PageStyle = nama_gaya
        except Exception:
            pass

    def _nilai_rujukan_luar(self, nama_dst):
        """Rumus yang merujuk file lain: bila sheet yang dirujuk ada di workbook ini -> rujukan lokal; selain itu
        -> nilai."""
        sh = self._sh(nama_dst)
        lokal = set(self.sheets())
        cur = sh.createCursor()
        cur.gotoEndOfUsedArea(False)
        nr, nc = cur.RangeAddress.EndRow + 1, cur.RangeAddress.EndColumn + 1
        data = sh.getCellRangeByPosition(0, 0, nc - 1, nr - 1).getFormulaArray()
        for r, baris in enumerate(data):
            for c, f in enumerate(baris):
                if isinstance(f, str) and f.startswith("=") and "'file:" in f:
                    f2 = re.sub(r"'file:[^']*'#\$?('?)([^'.#]+)\1\.",
                                lambda m: f"$'{m.group(2)}'." if m.group(2) in lokal else m.group(0), f)
                    if "'file:" not in f2:
                        sh.getCellByPosition(c, r).setFormula(f2)
                        continue
                if isinstance(f, str) and f.startswith("=") and ("'file:" in f or "#REF" in f.upper()):
                    cell = sh.getCellByPosition(c, r)
                    if cell.getType().value == "TEXT" or (cell.getError() == 0 and cell.getString()
                                                          and not _angka(cell.getString())):
                        cell.setString(cell.getString())
                    else:
                        cell.setValue(cell.getValue() if cell.getError() == 0 else 0)
        try:
            for nm in list(self.doc.SheetLinks.ElementNames):
                self.doc.SheetLinks.removeByName(nm)
        except Exception:
            pass

    def sisip_gambar(self, sh, path, r1, c1, r2, c2, tepi=3):
        import uno
        ws = self._sh(sh)

        def isi():
            a = ws.getCellByPosition(c1 - 1, r1 - 1).Position
            b = ws.getCellByPosition(c2, r2).Position
            t = tepi * 35.278
            w, h = _muat(path, b.X - a.X - 2 * t, b.Y - a.Y - 2 * t)
            gp = self.ctx.ServiceManager.createInstanceWithContext("com.sun.star.graphic.GraphicProvider", self.ctx)
            g = self.doc.createInstance("com.sun.star.drawing.GraphicObjectShape")
            ws.DrawPage.add(g)
            g.Graphic = gp.queryGraphic((self._pv("URL", _url(os.path.abspath(path))),))
            try:  # jangkar sel dulu: memasang jangkar sesudah posisi menggeser gambar
                g.Anchor = ws.getCellByPosition(c1 - 1, r1 - 1)
            except Exception:
                pass
            g.Size = uno.createUnoStruct("com.sun.star.awt.Size", int(w), int(h))
            g.Position = uno.createUnoStruct("com.sun.star.awt.Point", int(a.X + (b.X - a.X - w) / 2),
                                             int(a.Y + (b.Y - a.Y - h) / 2))
            return g.Name
        return self._tanpa_kunci(isi)

    def bungkus(self, sh, r, c):
        self._sh(sh).getCellByPosition(c - 1, r - 1).IsTextWrapped = True

    def nama_bentuk(self, sh):
        dp = self._sh(sh).DrawPage
        return [dp.getByIndex(i).Name for i in range(dp.Count)]

    def hapus_bentuk_kecuali(self, sh, nama):
        """Hapus objek gambar/bentuk yang tidak ada di daftar nama (copyRange LibreOffice ikut menyalin objek
        yang menempel di sel baris pola)."""
        dp = self._sh(sh).DrawPage
        buang = [dp.getByIndex(i) for i in range(dp.Count) if dp.getByIndex(i).Name not in nama]
        for s_ in buang:
            dp.remove(s_)
        return len(buang)

    def gambar(self, sh):
        dp = self._sh(sh).DrawPage
        hasil = []
        for i in range(dp.Count):
            s = dp.getByIndex(i)
            if s.ShapeType == "com.sun.star.drawing.GraphicObjectShape":
                p, z = s.Position, s.Size
                hasil.append((i, p.X / 35.278, p.Y / 35.278, z.Width / 35.278, z.Height / 35.278))
        return hasil

    def ganti_gambar(self, sh, cocok, path_baru):
        dp = self._sh(sh).DrawPage
        target = []
        for i in range(dp.Count):
            s = dp.getByIndex(i)
            if s.ShapeType == "com.sun.star.drawing.GraphicObjectShape":
                z = s.Size
                if cocok(z.Width / 35.278, z.Height / 35.278):
                    target.append(s)
        if path_baru:
            gp = self.ctx.ServiceManager.createInstanceWithContext("com.sun.star.graphic.GraphicProvider", self.ctx)
            g = gp.queryGraphic((self._pv("URL", _url(os.path.abspath(path_baru))),))
            for s in target:
                s.Graphic = g
        else:
            for s in target:
                dp.remove(s)
        return len(target)

    def hitung(self):
        self.doc.calculateAll()

    def simpan(self, path):
        try:
            self.doc.removeActionLock()
            self.doc.unlockControllers()
            self.doc.enableAutomaticCalculation(True)
        except Exception:
            pass
        self.hitung()
        self.doc.storeToURL(_url(os.path.abspath(path)), (self._pv("FilterName", "Calc MS Excel 2007 XML"),))

    def tutup(self):
        try:
            self.doc.close(True)
        except Exception:
            pass
        try:
            self.desk.terminate()
        except Exception:
            pass
        try:
            self.proc.wait(timeout=20)
        except Exception:
            try:
                self.proc.kill()
            except Exception:
                pass
        shutil.rmtree(getattr(self, "_profil", ""), ignore_errors=True)


def _kosongkan_sel(cell):
    """Kosongkan isi sel Excel. Sel gabungan (merge): ClearContents bisa ditolak ("We can't do that to a merged
    cell"), jadi isi sel kiri-atas area gabungan diset kosong."""
    try:
        if (cell.MergeArea.Cells(1, 1) if cell.MergeCells else cell).Formula in ("", None):
            return  # sudah kosong: tidak perlu menyentuh Excel
    except Exception:  # noqa: BLE001
        pass
    try:
        if not cell.MergeCells:
            cell.ClearContents()
            return
    except Exception:  # noqa: BLE001
        pass
    try:
        sel = cell.MergeArea.Cells(1, 1)
    except Exception:  # noqa: BLE001
        sel = cell
    for cara in (lambda: setattr(sel, "Formula", ""), lambda: setattr(sel, "Value", None),
                 lambda: cell.MergeArea.ClearContents()):
        try:
            cara()
            return
        except Exception:  # noqa: BLE001
            continue
    raise GagalKantor(f"Sel {cell.Address} tidak bisa dikosongkan")


def _serial(d):
    """Tanggal -> nomor seri Excel (hari sejak 30-12-1899), tanpa zona waktu."""
    if isinstance(d, dt.datetime):
        return (d - dt.datetime(1899, 12, 30)).total_seconds() / 86400
    return float((d - dt.date(1899, 12, 30)).days)


def _muat(path, lebar, tinggi):
    """Ukuran gambar (rasio asli) yang muat di kotak lebar x tinggi."""
    try:
        from PIL import Image
        with Image.open(path) as im:
            rasio = im.width / max(im.height, 1)
    except Exception:
        rasio = lebar / max(tinggi, 1)
    lebar, tinggi = max(lebar, 1), max(tinggi, 1)
    if lebar / tinggi > rasio:
        return tinggi * rasio, tinggi
    return lebar, lebar / rasio


def _angka(s):
    try:
        float(str(s).replace(",", "."))
        return True
    except ValueError:
        return False


def _url(path):
    import uno
    return uno.systemPathToFileUrl(path)


def gabung_ke(file_tujuan, file_sumber, sheets, mesin=None, cadangan=True, log=print, sampul=None, blok=None):
    """Salin sheet hasil (file_sumber) ke workbook tujuan. Sheet bernama sama di tujuan diganti. Rujukan ke workbook
    sumber diarahkan ke sheet bernama sama di tujuan (atau dijadikan nilai). File tujuan dicadangkan dulu ke folder
    _cadangan. sampul = argumen sampul.bangun (sampul.TERAKHIR): sheet COVER tidak disalin, sampul dibangun langsung
    di file tujuan lalu ditumpuk ke COVER yang ada. Bila ada sheet lama yang hilang, file TIDAK disimpan."""
    import datetime as dt
    tujuan = os.path.abspath(file_tujuan)
    if cadangan:
        d = os.path.join(os.path.dirname(tujuan), "_cadangan")
        os.makedirs(d, exist_ok=True)
        nama, ext = os.path.splitext(os.path.basename(tujuan))
        salinan = os.path.join(d, f"{nama} {dt.datetime.now():%Y%m%d-%H%M%S}{ext}")
        shutil.copy2(tujuan, salinan)
        log(f"  cadangan: {salinan}")
    salin_ = [s for s in sheets if not (s == "COVER" and sampul)]
    if salin_:
        _lepas_nama(file_sumber, salin_, mesin, log)
    with buka(tujuan, mesin) as k:
        awal = k.sheets()
        log(f"  sheet di file tujuan: {awal}")
        salin = [s for s in sheets if not (s == "COVER" and sampul)]
        # blok: sheet yang sudah ada di tujuan hanya diperbarui kolom bloknya (mis. minggu terpilih di Mingguan)
        perbarui = {s: b for s, b in (blok or {}).items() if s in salin and s in k.sheets()}
        for s in perbarui:
            k.ganti_nama_sheet(s, f"_LAMA_{s}"[:31])
        diganti = {}  # sheet lama yang dibuat ulang: diganti nama dulu supaya rujukan sheet lain tidak jadi #REF!
        for s in salin:
            if s in k.sheets() and s != "COVER":
                if len(GANTI + s) <= 31 and GANTI + s not in k.sheets():
                    k.ganti_nama_sheet(s, GANTI + s)
                    diganti[s] = GANTI + s
                else:
                    k.hapus_sheet(s)
        cover_lama = None
        if "COVER" in salin and "COVER" in k.sheets():
            # sampul ditumpuk: COVER lama dipertahankan, sampul baru ditambahkan di bawahnya
            cover_lama = "_COVER_LAMA"
            k.ganti_nama_sheet("COVER", cover_lama)
        sebelum = set(k.sheets())
        if salin:
            k.impor_banyak(file_sumber, salin)
        baru = [s for s in k.sheets() if s not in sebelum]
        for s in salin:  # nama salinan berbeda dari sumber: kembalikan
            if s in k.sheets():
                continue
            calon = [b for b in baru if b not in salin and
                     (b.upper().startswith(s.upper()) or (s == "COVER" and _penanda_cover(k, b)))]
            if calon:
                log(f"  (sheet '{s}' masuk sebagai '{calon[0]}', dinamai ulang)")
                k.ganti_nama_sheet(calon[0], s)
        hilang = [s for s in salin if s not in k.sheets()]
        if hilang:
            raise GagalKantor(f"Sheet {hilang} tidak ikut tersalin ke file tujuan (file tidak diubah). "
                              f"Sheet baru: {baru}; semua sheet: {k.sheets()}")
        for s in salin:
            if s != "COVER" or not cover_lama:
                log(f"  + sheet '{s}' ditambahkan")
        if diganti:  # rujukan sheet lain (mis. Mingguan -> TS) dialihkan ke sheet baru, lalu sheet lama dihapus
            n = _alihkan_rujukan(k, diganti, [x for x in k.sheets() if x not in diganti.values() and x not in baru])
            for asli, lama in diganti.items():
                try:
                    k.pindah_sheet(asli, lama)  # sheet baru menempati posisi sheet lama
                except Exception:  # noqa: BLE001
                    pass
                k.hapus_sheet(lama)
            if n:
                log(f"  {n} rumus di sheet lain diarahkan ke sheet baru ({', '.join(diganti)})")
        if cover_lama:
            _tumpuk_cover(k, cover_lama, "COVER", log)
        for s, b in perbarui.items():
            _perbarui_blok(k, s, f"_LAMA_{s}"[:31], b, log)
        if sampul and "COVER" in sheets:  # sampul dibangun langsung di file tujuan (tanpa salin sheet COVER)
            import sampul as sp
            arg = dict(sampul)
            sp.bangun(k, arg.pop("daftar"), log=log, nama="COVER", tambah=True, **arg)
        # pengaman: sheet lama tidak boleh hilang (kecuali yang memang diganti)
        hilang = [s for s in awal if s not in k.sheets() and s not in sheets and s != "COVER"]
        if hilang or ("COVER" in awal and not any(x.startswith("COVER") for x in k.sheets())):
            raise GagalKantor(f"Sheet {hilang or ['COVER']} hilang saat menggabung; file TIDAK disimpan (tetap seperti "
                              f"semula). Sebelum: {awal}; sesudah: {k.sheets()}")
        k.hitung()  # rumus link (ke Database / sheet sumber) dihitung ulang di file tujuan sebelum disimpan
        k.simpan(tujuan)
        log(f"  sheet sesudah digabung: {k.sheets()}")
    return tujuan


GANTI = "_GANTI_"


def _alihkan_rujukan(k, diganti, sheets):
    """Rumus di `sheets` yang merujuk sheet lama (bernama GANTI + nama) diarahkan ke sheet baru bernama sama
    (Excel: '_GANTI_TS'! / _GANTI_TS!; LibreOffice: $_GANTI_TS. / $'_GANTI_TS'.). Kembalikan jumlah rumus."""
    n = 0
    for sh in sheets:
        r2, c2 = k.baris_terakhir(sh), k.kolom_terakhir(sh)
        if r2 < 1 or c2 < 1:
            continue
        for ri, baris in enumerate(k.baca_rumus_blok(sh, 1, 1, r2, c2), 1):
            for ci, f in enumerate(baris, 1):
                if not (isinstance(f, str) and f.startswith("=") and GANTI in f):
                    continue
                f2 = f
                for asli, lama in diganti.items():
                    for akhir in ("'", "!", "."):
                        f2 = f2.replace(lama + akhir, asli + akhir)
                if f2 != f:
                    k.tulis_rumus_asli(sh, ri, ci, f2)
                    n += 1
    return n


def _lepas_nama(file_sumber, sheets, mesin=None, log=print):
    """File sementara: rumus yang memakai nama range (pekerjaan, nospk, ...) diganti rujukan sel langsung
    (Database!$C$4), lalu semua nama range dihapus. Template punya ratusan nama yang juga ada di file tujuan;
    Excel menolak menyalin sheet yang membawa nama bentrok (dialog Name Conflict)."""
    with buka(file_sumber, mesin) as k:
        rujuk = k.nama_rujukan()
        pola = re.compile(r"(?<![\w.!$'])(" + "|".join(sorted(map(re.escape, rujuk), key=len, reverse=True)) +
                          r")(?![\w(!'])", re.I) if rujuk else None
        peta = {n.upper(): r for n, r in rujuk.items()}
        n_ganti = 0
        for sh in sheets:
            if not pola or sh not in k.sheets():
                continue
            r2, c2 = k.baris_terakhir(sh), k.kolom_terakhir(sh)
            for ri, baris in enumerate(k.baca_rumus_blok(sh, 1, 1, r2, c2), 1):
                for ci, f in enumerate(baris, 1):
                    if not (isinstance(f, str) and f.lstrip("{").startswith("=")):
                        continue
                    bagian = re.split(r'("[^"]*")', f.lstrip("{").rstrip("}"))  # teks dalam kutip tidak disentuh
                    baru = "".join(b if b.startswith('"') else pola.sub(lambda m: peta[m.group(1).upper()], b)
                                   for b in bagian)
                    if baru != f.lstrip("{").rstrip("}"):
                        k.tulis_rumus_asli(sh, ri, ci, baru)
                        n_ganti += 1
        k.hapus_semua_nama()
        k.simpan(os.path.abspath(file_sumber))
    log(f"  {n_ganti} rumus nama range -> rujukan sel langsung (file sementara)")


def _perbarui_blok(k, baru, lama, blok, log=print):
    """Salin kolom blok terpilih dari sheet `baru` ke sheet `lama` (blok lain di `lama` tidak disentuh), lalu `lama`
    kembali bernama `baru`. Susunan baris (kolom B:J) harus sama; bila beda -> galat (file tidak disimpan)."""
    k.hitung()  # rumus link sheet baru (sudah diarahkan ke file ini) dihitung dulu sebelum dibandingkan
    r_akhir = max(k.baris_terakhir(baru), k.baris_terakhir(lama))
    kiri_b = k.baca_blok(baru, 1, 2, r_akhir, 10)
    kiri_l = k.baca_blok(lama, 1, 2, r_akhir, 10)
    norm = lambda v: "" if v in (None, "", " ") else " ".join(str(v).split())  # noqa: E731
    beda = [r + 1 for r, (a, b) in enumerate(zip(kiri_b, kiri_l))
            if [norm(x) for x in a[:2]] != [norm(x) for x in b[:2]]]
    if beda:
        k.ganti_nama_sheet(lama, baru + " (lama)")
        raise GagalKantor(f"Susunan baris sheet '{baru}' di file berbeda dengan yang baru dibuat (mis. TS / RAB berubah, "
                          f"baris {beda[:5]}): pilih 'semua' minggu untuk membuat ulang sheet ini. File tidak diubah.")
    for c1, c2 in blok["kolom"]:
        k.salin_blok(baru, 1, c1, r_akhir, c2, lama, 1, c1)
    if blok.get("area"):
        k.area_cetak_banyak(lama, blok["area"])
    k.hapus_sheet(baru)
    k.ganti_nama_sheet(lama, baru)
    log(f"  + sheet '{baru}': {len(blok['kolom'])} blok diperbarui, blok lain tetap")


def _penanda_cover(k, sh):
    try:
        return str(k.baca(sh, 1, 11) or "").startswith("cover:")
    except Exception:  # noqa: BLE001
        return False


def _tumpuk_cover(k, lama, baru, log=print):
    """Tambahkan sampul di sheet `baru` ke bawah sheet `lama` (format sampul.py: 44 baris/sampul, penanda di
    kolom K); sampul yang penandanya sudah ada dilewati. Hasil: sheet COVER."""
    import sampul
    T, K = sampul.TINGGI, sampul.KOL_PENANDA
    n_lama = -(-k.baris_terakhir(lama) // T)
    pen_lama = [k.baca(lama, 1 + i * T, K) for i in range(n_lama)]
    if not (pen_lama and str(pen_lama[0] or "").startswith("cover:")):
        # COVER lama bukan susunan sampul app (mis. COVER template lama): simpan terpisah
        k.ganti_nama_sheet(lama, "COVER (lama)")
        log("  * COVER lama bukan susunan sampul app: disimpan sebagai 'COVER (lama)', COVER baru ditambahkan")
        return
    n_baru = -(-k.baris_terakhir(baru) // T)
    tambah = 0
    for i in range(n_baru):
        pen = k.baca(baru, 1 + i * T, K)
        if pen in pen_lama:
            log(f"  - sampul {str(pen)[6:]} sudah ada di COVER (dilewati)")
            continue
        k.salin_blok(baru, 1 + i * T, 1, (i + 1) * T, K, lama, 1 + (n_lama + tambah) * T, 1)
        tambah += 1
        log(f"  + sampul {str(pen)[6:]} ditambahkan ke COVER")
    n = n_lama + tambah
    k.pemisah_halaman(lama, [1 + i * T for i in range(n)])
    k.area_cetak(lama, 1, 2, n * T, 10)
    k.hapus_sheet(baru)
    k.ganti_nama_sheet(lama, "COVER")
