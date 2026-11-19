#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Generate laporan HARIAN, MINGGUAN, BULANAN dan KURVA S dari file laporan fisik, memakai sheet-sheet
laporan fisik itu sendiri sebagai TEMPLATE (format, sel gabung, lebar kolom, tinggi baris, pengaturan cetak).

- Mingguan  : sheet "Mingguan…"  -> kolom identitas/item (A..J) + blok kolom minggu terpilih.
- Bulanan   : sheet "Bulanan…"   -> kolom identitas/item (A..J) + blok kolom bulan terpilih.
- Harian    : sheet "Harian"     -> blok 1 hari (42 baris x C..R) untuk tiap tanggal di minggu terpilih.
              Daftar "pekerjaan yang dilaksanakan hari ini" + volume DIHITUNG dari progres mingguan
              (volume minggu ini dibagi rata ke hari kerja). Tenaga, bahan, alat, cuaca, SMKK diambil dari
              blok harian yang sudah ada untuk tanggal itu (atau blok terdekat sebelumnya).
- Kurva S   : sheet jadwal (SC add / TS add / SC / TS) disalin + gambar kurva S rencana vs realisasi
              diletakkan di posisi grafik aslinya.

Output: workbook BARU (file laporan fisik asli tidak diubah), digabung (1 file, banyak sheet) atau dipisah
(1 file per laporan), opsional PDF (Excel di Windows, atau LibreOffice bila ada).
"""
import datetime as dt
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from copy import copy

import openpyxl
from openpyxl.utils import get_column_letter

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import buat_laporan as bl  # noqa: E402
import laporan_fisik as lf  # noqa: E402

ROMAWI = bl.ROMAWI
HARI = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"]
txt = bl.txt


# ----------------------------------------------------------------- salin blok (nilai + format)
def salin_blok(src, dst, baris, kolom, baris0, kolom0, nilai_override=None):
    """Salin sel src[baris x kolom] ke dst mulai (baris0, kolom0). baris/kolom = daftar indeks (boleh loncat).
    Nilai diambil dari src (workbook data_only -> hasil rumus). Sel gabung yang utuh di dalam blok ikut disalin."""
    peta_b = {r: baris0 + i for i, r in enumerate(baris)}
    peta_k = {c: kolom0 + i for i, c in enumerate(kolom)}
    for r in baris:
        for c in kolom:
            s = src.cell(r, c)
            d = dst.cell(peta_b[r], peta_k[c])
            v = s.value
            if isinstance(v, str) and v.startswith("="):
                v = None  # rumus tanpa hasil tersimpan
            d.value = v
            if s.has_style:
                d.font, d.border, d.fill = copy(s.font), copy(s.border), copy(s.fill)
                d.number_format, d.alignment, d.protection = s.number_format, copy(s.alignment), copy(s.protection)
        if src.row_dimensions[r].height is not None:
            dst.row_dimensions[peta_b[r]].height = src.row_dimensions[r].height
    for c in kolom:
        lb = src.column_dimensions[get_column_letter(c)].width
        if lb:
            dst.column_dimensions[get_column_letter(peta_k[c])].width = lb
    set_b, set_k = set(baris), set(kolom)
    for m in src.merged_cells.ranges:
        rr = range(m.min_row, m.max_row + 1)
        cc = range(m.min_col, m.max_col + 1)
        if all(r in set_b for r in rr) and all(c in set_k for c in cc):
            r1, r2 = peta_b[m.min_row], peta_b[m.max_row]
            c1, c2 = peta_k[m.min_col], peta_k[m.max_col]
            if (r2 - r1 == m.max_row - m.min_row) and (c2 - c1 == m.max_col - m.min_col) and (r1, c1) != (r2, c2):
                dst.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    if nilai_override:
        for (r, c), v in nilai_override.items():
            if r in peta_b and c in peta_k:
                _tulis(dst, peta_b[r], peta_k[c], v)
    return peta_b, peta_k


def _tulis(ws, r, c, v):
    """Tulis nilai; bila sel bagian dari sel gabung, tulis ke sel kiri-atasnya."""
    for m in ws.merged_cells.ranges:
        if m.min_row <= r <= m.max_row and m.min_col <= c <= m.max_col:
            r, c = m.min_row, m.min_col
            break
    ws.cell(r, c).value = v


def atur_cetak(src, dst, baris_akhir, kolom_akhir, pemisah_baris=()):
    ps, pd = src.page_setup, dst.page_setup
    pd.orientation = ps.orientation or "portrait"
    pd.paperSize = ps.paperSize or dst.PAPERSIZE_A4
    dst.sheet_properties.pageSetUpPr.fitToPage = True
    pd.fitToWidth, pd.fitToHeight = 1, 0
    dst.page_margins = copy(src.page_margins)
    dst.print_options.horizontalCentered = True
    dst.print_area = f"A1:{get_column_letter(kolom_akhir)}{baris_akhir}"
    from openpyxl.worksheet.pagebreak import Break
    for r in pemisah_baris:
        dst.row_breaks.append(Break(id=r))
    dst.sheet_view.showGridLines = False


def baris_terpakai(ws, kolom):
    akhir = 1
    for r in range(1, ws.max_row + 1):
        if any(ws.cell(r, c).value not in (None, "") for c in kolom):
            akhir = r
    return akhir


# ----------------------------------------------------------------- mingguan / bulanan
def blok_periode(ws, awalan):
    """{nomor: kolom 's/d' header} untuk header 'MINGGU X' / 'BULAN X' di baris 1..14."""
    hasil = {}
    for r in range(1, 15):
        for c in range(1, ws.max_column + 1):
            v = txt(ws.cell(r, c).value).upper()
            if v.startswith(awalan + " ") and bl.is_romawi(v.split(" ", 1)[1].strip()):
                hasil[ROMAWI.index(v.split(" ", 1)[1].strip())] = c
        if hasil:
            break
    return hasil


def sheet_periode(wb, awalan_sheet, awalan_header):
    """{nomor periode: (nama sheet, kolom s/d)} — sheet terakhir menang (mis. 'Mingguan Add')."""
    hasil = {}
    for nm in wb.sheetnames:
        u = nm.strip().upper()
        if (u.startswith(awalan_sheet) or (awalan_sheet == "BULANAN" and "PPK NEW" in u)) and "LAMA" not in u:
            for k, c in blok_periode(wb[nm], awalan_header).items():
                hasil[k] = (nm, c)
    return hasil


def gen_periode(wbv, wb_out, jenis, nomor, judul_sheet):
    """Satu sheet laporan mingguan/bulanan untuk periode `nomor` dari template sheet laporan fisik."""
    awal_s, awal_h = ("MINGGUAN", "MINGGU") if jenis == "mingguan" else ("BULANAN", "BULAN")
    peta = sheet_periode(wbv, awal_s, awal_h)
    if nomor not in peta:
        return None
    nm, c = peta[nomor]
    src = wbv[nm]
    kolom = list(range(1, 11)) + list(range(c - 2, c + 3))
    akhir = baris_terpakai(src, kolom)
    dst = wb_out.create_sheet(judul_sheet[:31])
    salin_blok(src, dst, list(range(1, akhir + 1)), kolom, 1, 1)
    # judul "LAPORAN MINGGUAN" ada di tengah sheet asli (mis. I1) -> sudah ikut bila di kolom A..J
    atur_cetak(src, dst, akhir, len(kolom))
    return dst


# ----------------------------------------------------------------- harian
def indeks_harian(ws):
    """{tanggal: (baris0, kolom0)} blok harian di sheet Harian (tanggal di sel kanan 'Tanggal')."""
    hasil = {}
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            if txt(ws.cell(r, c).value) == "Tanggal":
                v = ws.cell(r, c + 2).value
                d = bl.parse_tgl(v) if not isinstance(v, (dt.date, dt.datetime)) else v
                if d:
                    d = dt.datetime(d.year, d.month, d.day)
                    # baris0 = baris 'LAPORAN HARIAN' di atasnya, kolom0 = kolom 'NO.' (2 kolom kiri 'Tanggal' - 9)
                    r0 = next((rr for rr in range(r, max(r - 8, 0), -1)
                               if txt(ws.cell(rr, c - 9).value).upper().startswith("LAPORAN HARIAN")), r - 4)
                    hasil[d] = (r0, c - 9)
    return hasil


def _cari_label(ws, r0, c0, teks, tinggi=42, lebar=16):
    for r in range(r0, r0 + tinggi):
        for c in range(c0, c0 + lebar):
            if txt(ws.cell(r, c).value).upper().startswith(teks):
                return r, c
    return None


def gen_harian(wbv, d, wb_out, minggu, hari_kerja=6, judul_sheet=None):
    """Satu sheet berisi laporan harian semua tanggal pada minggu-minggu terpilih (1 halaman per hari)."""
    if "Harian" not in wbv.sheetnames and not any(n.strip().upper() == "HARIAN" for n in wbv.sheetnames):
        return None
    src = wbv[next(n for n in wbv.sheetnames if n.strip().upper() == "HARIAN")]
    idx = indeks_harian(src)
    if not idx:
        return None
    tgl_urut = sorted(idx)
    # progres per item per minggu dari sheet Mingguan
    item_minggu = {}
    for nm, (it, _) in d["mingguan_item"].items():
        for x in it:
            for k, m in x["minggu"].items():
                v = lf.angka(m["ini"])
                if v and v > 0:
                    item_minggu.setdefault(k, {})[x["baris"], nm] = (x["nama"], v, x["satuan"])
    dst = wb_out.create_sheet((judul_sheet or "Harian")[:31])
    baris_tulis, pemisah, lebar_blok, n_hari = 1, [], 0, 0
    for k in minggu:
        if k > len(d["minggu"]):
            continue
        w = d["minggu"][k - 1]
        tanggal = [w["mulai"] + dt.timedelta(days=i) for i in range((w["sampai"] - w["mulai"]).days + 1)]
        kerja = [t for t in tanggal if t.weekday() < hari_kerja]
        pekerjaan = list((item_minggu.get(k) or {}).values())
        for t in tanggal:
            t = dt.datetime(t.year, t.month, t.day)
            dasar = max((x for x in tgl_urut if x <= t), default=tgl_urut[0])
            r0, c0 = idx[dasar]
            tinggi = 42
            akhir_r = r0 + tinggi - 1
            kolom = list(range(c0 - 1, c0 + 16))
            peta_b, peta_k = salin_blok(src, dst, list(range(r0, akhir_r + 1)), kolom, baris_tulis, 1)
            lebar_blok = len(kolom)
            # hari & tanggal
            pos = _cari_label(src, r0, c0, "TANGGAL")
            if pos:
                _tulis(dst, peta_b[pos[0]], peta_k[pos[1] + 2], t)
                dst.cell(peta_b[pos[0]], peta_k[pos[1] + 2]).number_format = "dd mmmm yyyy"
            pos = _cari_label(src, r0, c0, "HARI")
            if pos and txt(src.cell(*pos).value).upper() == "HARI":
                _tulis(dst, peta_b[pos[0]], peta_k[pos[1] + 2], HARI[t.weekday()])
            # daftar pekerjaan hari ini + volume
            pos = _cari_label(src, r0, c0, "PEKERJAAN YANG DILAKSANA")
            if pos:
                r_isi, c_isi = pos[0] + 2, pos[1]
                r_max = next((r for r in range(r_isi, r0 + tinggi)
                              if txt(src.cell(r, c0 + 1).value).upper() == "JUMLAH"), r_isi + 10)
                for r in range(r_isi, r_max + 1):
                    for dc in range(0, 4):
                        _tulis(dst, peta_b[r], peta_k[c_isi + dc], None)
                if t.weekday() >= hari_kerja:
                    isi = [("Libur", None, "")]
                elif not pekerjaan:
                    isi = [("Tidak ada pekerjaan fisik", None, "")]
                else:
                    isi = [(nama, round(v / len(kerja), 3), sat) for nama, v, sat in pekerjaan]
                muat = r_max - r_isi + 1
                if len(isi) > muat:
                    sisa = len(isi) - muat + 1
                    isi = isi[:muat - 1] + [(f"… dan {sisa} item lainnya (lihat laporan mingguan)", None, "")]
                for i, (nama, vol, sat) in enumerate(isi):
                    rr = peta_b[r_isi + i]
                    _tulis(dst, rr, peta_k[c_isi], nama)
                    if vol is not None:
                        _tulis(dst, rr, peta_k[c_isi + 1], vol)
                        _tulis(dst, rr, peta_k[c_isi + 2], sat)
            baris_tulis += tinggi
            pemisah.append(baris_tulis - 1)
            n_hari += 1
    if not n_hari:
        wb_out.remove(dst)
        return None
    atur_cetak(src, dst, baris_tulis - 1, lebar_blok, pemisah[:-1])
    return dst


# ----------------------------------------------------------------- kurva S
def _anchor_grafik(path_xlsx, nama_sheet):
    """(kolom0, baris0, kolom1, baris1) posisi grafik pertama di sheet (dari XML drawing), atau None."""
    try:
        with zipfile.ZipFile(path_xlsx) as z:
            target = lf._path_sheet_xml(z, nama_sheet)
            rels = target.replace("worksheets/", "worksheets/_rels/") + ".rels"
            if rels not in z.namelist():
                return None
            r = z.read(rels).decode("utf-8")
            m = re.search(r'Target="([^"]*drawing[^"]*)"', r)
            if not m:
                return None
            dpath = os.path.normpath(os.path.join(os.path.dirname(target), m.group(1))).replace("\\", "/")
            x = z.read(dpath).decode("utf-8")
            for a in re.finditer(r"<xdr:twoCellAnchor.*?</xdr:twoCellAnchor>", x, re.S):
                if "chart" not in a.group(0):
                    continue
                f = re.search(r"<xdr:from><xdr:col>(\d+)</xdr:col>.*?<xdr:row>(\d+)</xdr:row>", a.group(0), re.S)
                t = re.search(r"<xdr:to><xdr:col>(\d+)</xdr:col>.*?<xdr:row>(\d+)</xdr:row>", a.group(0), re.S)
                if f and t:
                    return int(f.group(1)), int(f.group(2)), int(t.group(1)), int(t.group(2))
    except Exception:
        return None
    return None


def gen_kurva(path_xlsx, wbv, d, wb_out, sampai, folder_tmp, judul_sheet="Kurva S"):
    nama = next((n for n in wbv.sheetnames if n.strip().upper() == d["sheet_jadwal"]), None)
    if not nama:
        return None
    src = wbv[nama]
    akhir_c = min(src.max_column, 260)
    akhir_r = baris_terpakai(src, range(1, min(akhir_c, 40)))
    dst = wb_out.create_sheet(judul_sheet[:31])
    salin_blok(src, dst, list(range(1, akhir_r + 1)), list(range(1, akhir_c + 1)), 1, 1)
    # realisasi hanya sampai minggu terpilih
    d2 = dict(d)
    d2["real"] = d["real"][:sampai]
    png = os.path.join(folder_tmp, f"kurva_{id(dst)}.png")
    lf.gambar_kurva(d2, f"Kurva S — s/d Minggu ke-{ROMAWI[sampai]}", png)
    from openpyxl.drawing.image import Image as XLImage
    img = XLImage(png)
    anc = _anchor_grafik(path_xlsx, nama)
    if anc:
        c0, r0, c1, r1 = anc
        lebar = sum((src.column_dimensions[get_column_letter(c + 1)].width or 8.43) * 7 for c in range(c0, c1 + 1))
        tinggi = sum((src.row_dimensions[r + 1].height or 15) * 96 / 72 for r in range(r0, r1 + 1))
        rasio = min(lebar / img.width, tinggi / img.height)
        img.width, img.height = img.width * rasio, img.height * rasio
        dst.add_image(img, f"{get_column_letter(c0 + 1)}{r0 + 1}")
    else:
        img.width, img.height = img.width * 0.5, img.height * 0.5
        dst.add_image(img, f"{get_column_letter(akhir_c + 2)}2")
    atur_cetak(src, dst, akhir_r, akhir_c)
    if src.print_area:
        try:
            dst.print_area = src.print_area.split("!")[-1].replace("$", "").split(",")[0]
        except Exception:
            pass
    return dst


# ----------------------------------------------------------------- PDF
def ke_pdf(path_xlsx):
    """PDF dari workbook hasil: Excel (Windows) atau LibreOffice. Kembalikan path PDF atau None."""
    keluar = os.path.splitext(path_xlsx)[0] + ".pdf"
    if sys.platform.startswith("win"):
        try:
            import pythoncom
            import win32com.client as win32
            pythoncom.CoInitialize()
            xl = win32.DispatchEx("Excel.Application")
            xl.Visible = False
            xl.DisplayAlerts = False
            try:
                wb = xl.Workbooks.Open(os.path.abspath(path_xlsx))
                wb.ExportAsFixedFormat(0, os.path.abspath(keluar))
                wb.Close(False)
            finally:
                xl.Quit()
            return keluar
        except Exception as e:
            print(f"  * PDF lewat Excel gagal: {e}")
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        tmp = tempfile.mkdtemp(prefix="pdf_fisik_")
        try:
            subprocess.run([soffice, "--headless", "--norestore", "--convert-to", "pdf", "--outdir", tmp, path_xlsx],
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=600)
            hasil = os.path.join(tmp, os.path.splitext(os.path.basename(path_xlsx))[0] + ".pdf")
            if os.path.exists(hasil):
                shutil.move(hasil, keluar)
                return keluar
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
    print("  * PDF tidak dibuat (butuh Microsoft Excel atau LibreOffice).")
    return None


# ----------------------------------------------------------------- utama
def generate(path_xlsx, label, jenis, minggu_spec="terakhir", bulan_spec="terakhir", gabung=True, pdf=True,
             hari_kerja=6, out_dir="."):
    """jenis: subset dari ['harian','mingguan','bulanan','kurva']. Kembalikan daftar file hasil."""
    d = lf.muat(path_xlsx)
    wbv = d["_wb"]
    n_real = len(d["real"])
    tersedia_m = sorted(sheet_periode(wbv, "MINGGUAN", "MINGGU"))
    tersedia_b = sorted(sheet_periode(wbv, "BULANAN", "BULAN"))
    mg = bl.pilih_periode(minggu_spec, [k for k in tersedia_m if k <= n_real] or tersedia_m)
    bg = bl.pilih_periode(bulan_spec, tersedia_b)
    tmp = tempfile.mkdtemp(prefix="gen_fisik_")
    rencana = []  # (kunci, judul sheet, fungsi pembuat)
    if "harian" in jenis:
        if mg:
            rencana.append(("harian", f"Harian {bl.teks_periode(mg)}".replace("ke-", "M "),
                            lambda wb, j: gen_harian(wbv, d, wb, mg, hari_kerja, j)))
        else:
            print(f"  * {label}: tidak ada minggu yang cocok untuk laporan harian.")
    if "mingguan" in jenis:
        for k in mg:
            rencana.append(("mingguan", f"Mingguan {ROMAWI[k]}", lambda wb, j, k=k: gen_periode(wbv, wb, "mingguan", k, j)))
    if "bulanan" in jenis:
        for b in bg:
            rencana.append(("bulanan", f"Bulanan {ROMAWI[b]}", lambda wb, j, b=b: gen_periode(wbv, wb, "bulanan", b, j)))
        if not bg:
            print(f"  * {label}: tidak ada bulan yang cocok ({bulan_spec}).")
    if "kurva" in jenis:
        sampai = max(mg) if mg else n_real
        rencana.append(("kurva", f"Kurva S s.d. M {ROMAWI[sampai]}",
                        lambda wb, j, s=sampai: gen_kurva(path_xlsx, wbv, d, wb, s, tmp, j)))
    hasil = []

    def simpan(wb, nama):
        if not wb.sheetnames:
            return
        p = os.path.join(out_dir, nama + ".xlsx")
        try:
            wb.save(p)
        except PermissionError:
            raise SystemExit(f"Tidak bisa menyimpan (file sedang dibuka?): {p}")
        hasil.append(p)
        print(f"  {os.path.basename(p)}: {', '.join(wb.sheetnames)}")
        if pdf:
            pp = ke_pdf(p)
            if pp:
                hasil.append(pp)
                print(f"Selesai: {pp}")

    per = (f"minggu {bl.teks_periode(mg)}" if mg else "") + (f", bulan {bl.teks_periode(bg)}" if bg and "bulanan" in jenis else "")
    if gabung:
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        for kunci, judul, fn in rencana:
            if fn(wb, judul) is None:
                print(f"  * {label}: {judul} tidak dibuat (template tidak ditemukan di laporan fisik).")
        simpan(wb, f"LAPORAN FISIK {per.strip(', ')} - {label}".replace("  ", " "))
    else:
        nama_jenis = {"harian": "Laporan Harian", "mingguan": "Laporan Mingguan", "bulanan": "Laporan Bulanan",
                      "kurva": "Kurva S"}
        for kunci in ("harian", "mingguan", "bulanan", "kurva"):
            bagian = [(j, fn) for k, j, fn in rencana if k == kunci]
            if not bagian:
                continue
            wb = openpyxl.Workbook()
            wb.remove(wb.active)
            for judul, fn in bagian:
                if fn(wb, judul) is None:
                    print(f"  * {label}: {judul} tidak dibuat (template tidak ditemukan).")
            per_j = {"harian": f"minggu {bl.teks_periode(mg)}", "mingguan": bl.teks_periode(mg),
                     "bulanan": bl.teks_periode(bg), "kurva": f"s.d. minggu {ROMAWI[max(mg) if mg else n_real]}"}[kunci]
            simpan(wb, f"{nama_jenis[kunci]} {per_j} - {label}")
    shutil.rmtree(tmp, ignore_errors=True)
    return hasil
