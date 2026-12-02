#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Modul LAPORAN FISIK (kontraktor) — untuk pembuat laporan fisik maupun pengawas yang memeriksa.

    python laporan_fisik.py "<folder DATA FISIK / folder paket / file .xlsx>" --cek
    python laporan_fisik.py "<...>" --kurva-s [--paket MENANGA] [--output <folder>]

--cek      Periksa kesalahan: total bobot, rencana kurva S, progres item melebihi volume / negatif,
           realisasi mundur / > 100%, minggu tanpa progres, deviasi kritis, tanggal minggu tidak
           bersambung, sel error Excel (#REF!, #NAME?, #DIV/0!, ...), nilai rumus belum terhitung.
           Hasil: daftar temuan di layar + "CEK LAPORAN FISIK - <paket>.txt".
--kurva-s  Kurva S rencana vs realisasi: PNG + PDF (gambar) dan XLSX (tabel + grafik Excel yang bisa diedit).

Semua hanya MEMBACA file laporan fisik (tidak mengubah apa pun).
Butuh: openpyxl, pillow.
"""
import argparse
import datetime as dt
import os
import re
import sys
import warnings

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import openpyxl  # noqa: E402

import buat_laporan as bl  # noqa: E402

ROMAWI = bl.ROMAWI
txt = bl.txt
ERROR_EXCEL = ("#REF!", "#NAME?", "#DIV/0!", "#VALUE!", "#N/A", "#NUM!", "#NULL!")


# ----------------------------------------------------------------- baca item per baris
def baca_item_mingguan(ws):
    """Item per baris dari satu sheet 'Mingguan…':
    [{baris, no, nama, satuan, volume, bobot, minggu: {k: {lalu, ini, sd, pct, thd}}}] + total per minggu."""
    blok, hdr = [], None
    for r in range(1, 15):
        for c in range(1, ws.max_column + 1):
            v = txt(ws.cell(r, c).value).upper()
            if v.startswith("MINGGU ") and bl.is_romawi(v.split(" ", 1)[1].strip()):
                blok.append((ROMAWI.index(v.split(" ", 1)[1].strip()), c))
                hdr = r
        if blok:
            break
    if not blok:
        return [], {}, None
    item, parent, kelompok, r_induk = [], None, None, None
    total = {}
    for r in range(hdr + 1, ws.max_row + 1):
        if txt(ws.cell(r, 8).value).upper() == "JUMLAH":
            for k, c in blok:
                v = ws.cell(r, c + 2).value
                if isinstance(v, (int, float)):
                    total[k] = float(v)
            break
        b, c_, d_ = txt(ws.cell(r, 2).value), ws.cell(r, 3).value, ws.cell(r, 4).value
        bobot = ws.cell(r, 10).value
        if bl.is_romawi(b) and txt(c_):
            kelompok, parent, r_induk = b, None, None
            continue
        if not isinstance(bobot, (int, float)) or not bobot:
            if txt(c_) and txt(c_) not in ("0", "-"):
                parent, r_induk = txt(c_), r
            continue
        c_rapi = " ".join(txt(c_).split())
        induk = r_induk if (c_rapi == "-" or (not c_rapi and txt(d_))) and parent else None
        x = {"baris": r, "baris_induk": induk, "no": b, "nama": bl.nama_item(c_, d_, parent), "kelompok": kelompok,
             "satuan": txt(ws.cell(r, 9).value), "volume": ws.cell(r, 8).value, "bobot": float(bobot), "minggu": {}}
        for k, c in blok:
            g = lambda dc: ws.cell(r, c + dc).value  # noqa: E731
            x["minggu"][k] = {"lalu": g(-2), "ini": g(-1), "sd": g(0), "pct": g(1), "thd": g(2),
                              "kolom_ini": openpyxl.utils.get_column_letter(c - 1)}
        item.append(x)
    return item, total, hdr


def angka(v):
    return float(v) if isinstance(v, (int, float)) else None


def muat(path_xlsx):
    """Data ringkas (pakai pembaca laporan pengawasan) + item per sheet Mingguan."""
    d = bl.hitung(bl.baca_laporan_fisik(path_xlsx), dict(bl.KONFIG_DEFAULT))
    wb = openpyxl.load_workbook(path_xlsx, data_only=True)
    d["_wb"] = wb
    d["mingguan_item"] = {}
    for nm in wb.sheetnames:
        if nm.strip().upper().startswith("MINGGUAN"):
            it, tot, _ = baca_item_mingguan(wb[nm])
            if it:
                d["mingguan_item"][nm] = (it, tot)
    return d


# ----------------------------------------------------------------- cek kesalahan
def cek(path_xlsx, label=""):
    """Kembalikan daftar temuan [(tingkat, lokasi, pesan)]; tingkat: GALAT / PERINGATAN / INFO."""
    t = []
    try:
        d = muat(path_xlsx)
    except Exception as e:
        return [("GALAT", os.path.basename(path_xlsx), f"File tidak bisa dibaca sebagai laporan fisik: {e}")]
    wb = d["_wb"]
    nw = len(d["minggu"])

    # 1. total bobot per sheet Mingguan
    for nm, (it, tot) in d["mingguan_item"].items():
        jb = sum(x["bobot"] for x in it)
        if abs(jb - 100) > 0.05:
            t.append(("GALAT", nm, f"Total bobot item = {jb:.3f}% (seharusnya 100%)."))
        else:
            t.append(("INFO", nm, f"Total bobot {len(it)} item = {jb:.3f}%."))

    # 2. rencana kurva S
    for nama, renc in (("jadwal " + d["sheet_jadwal"], d["rencana_kum"]),
                       ("jadwal kontrak " + (d.get("sheet_jadwal_kontrak") or ""), d.get("rencana_kum_kontrak"))):
        if not renc:
            continue
        r = renc[:nw]
        if r and abs(r[-1] - 100) > 0.05:
            t.append(("GALAT", nama, f"Rencana kumulatif minggu terakhir = {r[-1]:.3f}% (seharusnya 100%)."))
        for i in range(1, len(r)):
            if r[i] < r[i - 1] - 1e-6:
                t.append(("GALAT", nama, f"Rencana kumulatif turun di minggu {ROMAWI[i + 1]}."))
                break

    # 3. progres item
    for nm, (it, tot) in d["mingguan_item"].items():
        for x in it:
            vol = angka(x["volume"])
            lok = f"{nm}!baris {x['baris']} ({x['no']} {x['nama'][:40]})"
            sebelum = None
            for k in sorted(x["minggu"]):
                m = x["minggu"][k]
                ini, sd = angka(m["ini"]), angka(m["sd"])
                if ini is not None and ini < -1e-9:
                    t.append(("GALAT", lok, f"Minggu {ROMAWI[k]}: volume minggu ini negatif ({ini:g})."))
                if sd is not None and vol and sd > vol * 1.0001 + 1e-9:
                    t.append(("GALAT", lok, f"Minggu {ROMAWI[k]}: s/d minggu ini {sd:g} melebihi volume {vol:g} {x['satuan']}."))
                if sd is not None and sebelum is not None and sd < sebelum - 1e-9:
                    t.append(("GALAT", lok, f"Minggu {ROMAWI[k]}: progres kumulatif turun ({sebelum:g} → {sd:g})."))
                if sd is not None:
                    sebelum = sd
            if vol is not None and vol <= 0:
                t.append(("PERINGATAN", lok, "Volume item 0 / kosong padahal punya bobot."))

    # 4. realisasi total
    real = [w["total"] for w in d["real"]]
    for i in range(1, len(real)):
        if real[i] < real[i - 1] - 1e-6:
            t.append(("GALAT", "Mingguan", f"Realisasi kumulatif turun di minggu {ROMAWI[i + 1]} "
                                           f"({real[i - 1]:.3f}% → {real[i]:.3f}%)."))
    if real and max(real) > 100.0005:
        t.append(("GALAT", "Mingguan", f"Realisasi kumulatif melebihi 100% ({max(real):.3f}%)."))
    for i in range(1, len(real)):
        if abs(real[i] - real[i - 1]) < 1e-9 and real[i] < 99.999:
            t.append(("PERINGATAN", "Mingguan", f"Minggu {ROMAWI[i + 1]}: tidak ada progres (tetap {real[i]:.3f}%)."))

    # 5. deviasi kritis (> 10% terlambat)
    for i, r in enumerate(real):
        _, renc = bl.jadwal_untuk(d, i + 1)
        if i < len(renc) and r - renc[i] < -10 and r < 99.999:
            t.append(("PERINGATAN", "Mingguan", f"Minggu {ROMAWI[i + 1]}: deviasi {r - renc[i]:.3f}% "
                                                f"(terlambat > 10%, kontrak kritis)."))

    # 6. tanggal minggu bersambung
    m = d["minggu"]
    for i in range(1, len(m)):
        if (m[i]["mulai"] - m[i - 1]["sampai"]).days != 1:
            t.append(("PERINGATAN", "Database", f"Minggu {m[i]['rom']} mulai {bl.tgl_id(m[i]['mulai'])}, tidak "
                                                f"bersambung dengan minggu {m[i - 1]['rom']} ({bl.tgl_id(m[i - 1]['sampai'])})."))
    if m and d.get("tgl_akhir") and m[-1]["sampai"] < d["tgl_akhir"]:
        t.append(("PERINGATAN", "Database", f"Jadwal minggu berakhir {bl.tgl_id(m[-1]['sampai'])}, sebelum akhir "
                                            f"kontrak {bl.tgl_id(d['tgl_akhir'])}."))

    # 7. sel error Excel
    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            continue
        err = []
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.strip() in ERROR_EXCEL:
                    err.append(f"{c.coordinate}={c.value.strip()}")
        if err:
            t.append(("GALAT", ws.title, f"{len(err)} sel error Excel: " + ", ".join(err[:8])
                      + (" …" if len(err) > 8 else "")))

    # 8. nilai rumus belum terhitung (file disimpan tanpa kalkulasi)
    try:
        wf = openpyxl.load_workbook(path_xlsx, data_only=False, read_only=True)
        for nm in list(d["mingguan_item"]) + [d["sheet_jadwal"]]:
            ws_f, ws_v = wf[nm] if nm in wf.sheetnames else None, wb[nm]
            if ws_f is None:
                continue
            rumus = kosong = 0
            for row in ws_f.iter_rows(max_row=min(ws_v.max_row, 200)):
                for c in row:
                    if isinstance(c.value, str) and c.value.startswith("="):
                        rumus += 1
                        if ws_v[c.coordinate].value is None:
                            kosong += 1
            if rumus and kosong / rumus > 0.3:
                t.append(("PERINGATAN", nm, f"{kosong} dari {rumus} rumus belum punya hasil. Buka file di Excel, "
                                            "tunggu terhitung, lalu Simpan, sebelum dicek ulang."))
        wf.close()
    except Exception:
        pass

    # ringkasan
    w = d["real"][-1]
    t.insert(0, ("INFO", label or "Ringkasan",
                 f"{len(d['real'])} minggu realisasi, progres {w['total']:.3f}% "
                 f"(minggu {ROMAWI[len(d['real'])]}), jadwal {nw} minggu, sheet jadwal: {d['sheet_jadwal']}"
                 + (f" (addendum mulai minggu {ROMAWI[min(d['minggu_add'])]})" if d.get("minggu_add") else "")))
    return t


# ----------------------------------------------------------------- kurva S
def data_kurva(d):
    nw = len(d["minggu"])
    baris = []
    real = [w["total"] for w in d["real"]]
    for i in range(nw):
        _, renc = bl.jadwal_untuk(d, i + 1)
        r_kum = d["rencana_kum"][i] if i < len(d["rencana_kum"]) else 100.0
        r_kon = (d["rencana_kum_kontrak"][i] if d.get("rencana_kum_kontrak") and i < len(d["rencana_kum_kontrak"])
                 else None)
        rl = real[i] if i < len(real) else None
        baris.append({"rom": d["minggu"][i]["rom"], "mulai": d["minggu"][i]["mulai"], "sampai": d["minggu"][i]["sampai"],
                      "rencana": r_kum, "kontrak": r_kon, "realisasi": rl,
                      "rencana_berlaku": renc[i] if i < len(renc) else 100.0})
    return baris


def _font(ukuran, tebal=False):
    from PIL import ImageFont
    nama = (["segoeuib.ttf", "arialbd.ttf", "DejaVuSans-Bold.ttf"] if tebal
            else ["segoeui.ttf", "arial.ttf", "DejaVuSans.ttf"])
    for n in nama:
        for folder in ("", r"C:\Windows\Fonts", "/usr/share/fonts/truetype/dejavu"):
            try:
                return ImageFont.truetype(os.path.join(folder, n) if folder else n, ukuran)
            except Exception:
                continue
    try:
        return ImageFont.load_default(size=ukuran)
    except TypeError:
        return ImageFont.load_default()


def gambar_kurva(d, judul, path_png, path_pdf=None):
    from PIL import Image, ImageDraw
    data = data_kurva(d)
    W, H = 2000, 1150
    L, R, T, B = 150, 70, 150, 230
    im = Image.new("RGB", (W, H), "white")
    g = ImageDraw.Draw(im)
    navy, abu, oranye, grid = (31, 56, 100), (150, 150, 150), (224, 138, 0), (222, 226, 232)
    f_judul, f, f_kecil = _font(40, True), _font(26), _font(22)
    g.text((L, 40), judul, fill=navy, font=f_judul)
    g.text((L, 95), f"Rencana vs realisasi kumulatif — {d.get('kontraktor', '')}", fill=(90, 90, 90), font=f_kecil)
    pw, ph = W - L - R, H - T - B
    n = len(data)
    x = lambda i: L + pw * i / n  # noqa: E731  (i = 0 .. n; titik minggu k di ujung kolom minggu k)
    y = lambda v: T + ph * (1 - v / 100)  # noqa: E731
    for v in range(0, 101, 10):
        g.line([(L, y(v)), (L + pw, y(v))], fill=grid, width=2)
        g.text((L - 20, y(v)), f"{v}%", fill=(90, 90, 90), font=f_kecil, anchor="rm")
    for i in range(n + 1):
        g.line([(x(i), T), (x(i), T + ph)], fill=grid, width=1)
    for i, b in enumerate(data):
        g.text(((x(i) + x(i + 1)) / 2, T + ph + 15), b["rom"], fill=(60, 60, 60), font=f_kecil, anchor="mt")
    g.text((L + pw / 2, T + ph + 55), "Minggu ke-", fill=(60, 60, 60), font=f, anchor="mt")
    g.rectangle([L, T, L + pw, T + ph], outline=(120, 120, 120), width=2)

    def garis(nilai, warna, tebal, putus=False):
        titik = [(x(0), y(0))] + [(x(i + 1), y(v)) for i, v in enumerate(nilai) if v is not None]
        if putus:
            for (a, b_) in zip(titik[:-1], titik[1:]):
                for s in range(0, 10, 2):
                    p = (a[0] + (b_[0] - a[0]) * s / 10, a[1] + (b_[1] - a[1]) * s / 10)
                    q = (a[0] + (b_[0] - a[0]) * (s + 1) / 10, a[1] + (b_[1] - a[1]) * (s + 1) / 10)
                    g.line([p, q], fill=warna, width=tebal)
        else:
            g.line(titik, fill=warna, width=tebal, joint="curve")
        for (px, py) in titik[1:]:
            g.ellipse([px - 7, py - 7, px + 7, py + 7], fill=warna)

    legenda = []
    if d.get("rencana_kum_kontrak"):
        garis([b["kontrak"] for b in data], abu, 5, putus=True)
        legenda.append((abu, "Rencana kontrak awal"))
        garis([b["rencana"] for b in data], navy, 5)
        legenda.append((navy, "Rencana addendum"))
    else:
        garis([b["rencana"] for b in data], navy, 5)
        legenda.append((navy, "Rencana"))
    garis([b["realisasi"] for b in data], oranye, 6)
    legenda.append((oranye, "Realisasi"))
    lx = L
    for warna, teks in legenda:
        g.line([(lx, H - 70), (lx + 60, H - 70)], fill=warna, width=7)
        g.text((lx + 75, H - 70), teks, fill=(40, 40, 40), font=f, anchor="lm")
        lx += 110 + g.textlength(teks, font=f)
    akhir = max((i for i, b in enumerate(data) if b["realisasi"] is not None), default=None)
    if akhir is not None:
        b = data[akhir]
        dev = b["realisasi"] - b["rencana_berlaku"]
        kotak = (f"Minggu {b['rom']}: rencana {bl.pct(b['rencana_berlaku'])}%, realisasi {bl.pct(b['realisasi'])}%, "
                 f"deviasi {'+' if dev > 0 else ''}{bl.pct(dev)}%")
        g.text((L + pw, 95), kotak, fill=navy, font=f_kecil, anchor="ra")
    im.save(path_png)
    if path_pdf:
        im.save(path_pdf, "PDF", resolution=200)
    return path_png


def excel_kurva(d, judul, path_xlsx):
    from openpyxl.chart import LineChart, Reference
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    data = data_kurva(d)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Kurva S"
    ws["A1"] = judul
    ws["A1"].font = Font(size=14, bold=True, color="1F3864")
    ws["A2"] = f"{d.get('pekerjaan', '')} — {d.get('kontraktor', '')}"
    kepala = ["Minggu", "Mulai", "Sampai", "Rencana kum. (%)"] + (
        ["Rencana kontrak awal (%)"] if d.get("rencana_kum_kontrak") else []) + ["Realisasi kum. (%)", "Deviasi (%)"]
    ws.append([])
    ws.append(kepala)
    garis = Side(style="thin", color="BFBFBF")
    for c in ws[4]:
        c.font, c.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F3864")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for b in data:
        dev = None if b["realisasi"] is None else round(b["realisasi"] - b["rencana_berlaku"], 3)
        ws.append([b["rom"], b["mulai"], b["sampai"], round(b["rencana"], 3)]
                  + ([round(b["kontrak"], 3) if b["kontrak"] is not None else None] if d.get("rencana_kum_kontrak") else [])
                  + [None if b["realisasi"] is None else round(b["realisasi"], 3), dev])
    for row in ws.iter_rows(min_row=4, max_row=4 + len(data), max_col=len(kepala)):
        for c in row:
            c.border = Border(top=garis, bottom=garis, left=garis, right=garis)
            if isinstance(c.value, (dt.date, dt.datetime)):
                c.number_format = "dd mmm yyyy"
            elif isinstance(c.value, float):
                c.number_format = "0.000"
    for kol, lebar in zip("ABCDEFG", (9, 13, 13, 16, 22, 18, 13)):
        ws.column_dimensions[kol].width = lebar
    ch = LineChart()
    ch.title, ch.y_axis.title, ch.x_axis.title = judul, "%", "Minggu ke-"
    ch.y_axis.scaling.min, ch.y_axis.scaling.max, ch.y_axis.majorUnit = 0, 100, 10
    ch.height, ch.width = 11, 24
    n = len(data)
    ch.add_data(Reference(ws, min_col=4, max_col=len(kepala) - 1, min_row=4, max_row=4 + n), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=5, max_row=4 + n))
    warna = ["1F3864", "A6A6A6", "E08A00"] if d.get("rencana_kum_kontrak") else ["1F3864", "E08A00"]
    for s, w in zip(ch.series, warna):
        s.graphicalProperties.line.solidFill = w
        s.graphicalProperties.line.width = 28000
        s.smooth = False
    ws.add_chart(ch, "I4")
    wb.save(path_xlsx)
    return path_xlsx


# ----------------------------------------------------------------- input progres mingguan
def minggu_tersedia(path_xlsx):
    """{nomor minggu: nama sheet Mingguan yang memuat kolomnya} (sheet terakhir menang, mis. 'Mingguan Add')."""
    wb = openpyxl.load_workbook(path_xlsx, data_only=True, read_only=False)
    hasil = {}
    for nm in wb.sheetnames:
        if nm.strip().upper().startswith("MINGGUAN"):
            it, _, _ = baca_item_mingguan(wb[nm])
            for x in it[:1]:
                for k in x["minggu"]:
                    hasil[k] = nm
    return hasil


def baca_input_minggu(path_xlsx, k, sheet=None):
    """Baris-baris isian minggu ke-k: [{baris, sel, no, nama, satuan, volume, lalu, ini, sd, rumus}]."""
    sheet = sheet or minggu_tersedia(path_xlsx).get(k)
    if not sheet:
        raise SystemExit(f"Minggu ke-{k} tidak ada di sheet Mingguan.")
    wv = openpyxl.load_workbook(path_xlsx, data_only=True)[sheet]
    wf = openpyxl.load_workbook(path_xlsx, data_only=False)[sheet]
    it, _, _ = baca_item_mingguan(wv)
    hasil = []
    for x in it:
        m = x["minggu"][k]
        sel = f"{m['kolom_ini']}{x['baris']}"
        isi_f = wf[sel].value
        hasil.append({"baris": x["baris"], "sel": sel, "no": x["no"], "nama": x["nama"], "satuan": x["satuan"],
                      "volume": angka(x["volume"]), "bobot": x["bobot"], "lalu": angka(m["lalu"]) or 0.0,
                      "ini": angka(m["ini"]), "sd": angka(m["sd"]),
                      "rumus": isinstance(isi_f, str) and isi_f.startswith("=")})
    return sheet, hasil


def _path_sheet_xml(z, nama_sheet):
    wbx = z.read("xl/workbook.xml").decode("utf-8")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    nama_esc = (nama_sheet.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
                .replace('"', "&quot;").replace("'", "&apos;"))
    m = None
    for cand in (nama_esc, nama_sheet):
        m = re.search(r'<sheet [^>]*name="%s"[^>]*>' % re.escape(cand), wbx)
        if m:
            break
    if not m:
        raise SystemExit(f"Sheet '{nama_sheet}' tidak ditemukan di file.")
    rid = re.search(r'r:id="([^"]+)"', m.group(0)).group(1)
    rel = re.search(r'<Relationship [^>]*Id="%s"[^>]*>' % re.escape(rid), rels).group(0)
    tgt = re.search(r'Target="([^"]+)"', rel).group(1)
    return tgt.lstrip("/") if tgt.startswith("/") else "xl/" + tgt


def _ref_kolom(ref):
    huruf = re.match(r"[A-Z]+", ref).group(0)
    n = 0
    for ch in huruf:
        n = n * 26 + ord(ch) - 64
    return n


def _set_sel(xml, ref, nilai):
    """Ganti isi satu sel di XML sheet (nilai angka / None = kosongkan). Atribut gaya dipertahankan."""
    v = "" if nilai is None else ("%.10g" % float(nilai))
    pola = re.compile(r'<c r="%s"((?:\s[^>]*?)?)(/>|>(.*?)</c>)' % ref, re.S)
    m = pola.search(xml)
    if m:
        if m.group(3) and "<f" in m.group(3):
            raise ValueError(f"Sel {ref} berisi rumus; tidak ditimpa.")
        atr = re.sub(r'\st="[^"]*"', "", m.group(1) or "")
        baru = f'<c r="{ref}"{atr}/>' if v == "" else f'<c r="{ref}"{atr}><v>{v}</v></c>'
        return xml[:m.start()] + baru + xml[m.end():]
    if v == "":
        return xml
    no_baris = re.search(r"\d+", ref).group(0)
    mr = re.search(r'<row r="%s"[^>]*?(/>|>(.*?)</row>)' % no_baris, xml, re.S)
    sel_baru = f'<c r="{ref}"><v>{v}</v></c>'
    if not mr:
        raise ValueError(f"Baris {no_baris} tidak ada di sheet.")
    if mr.group(1) == "/>":
        awal = xml[mr.start():mr.end() - 2]
        return xml[:mr.start()] + awal + ">" + sel_baru + "</row>" + xml[mr.end():]
    isi = mr.group(2)
    kol = _ref_kolom(ref)
    pos = len(isi)
    for mc in re.finditer(r'<c r="([A-Z]+)\d+"', isi):
        if _ref_kolom(mc.group(1)) > kol:
            pos = mc.start()
            break
    awal_isi = mr.start(2)
    return xml[:awal_isi + pos] + sel_baru + xml[awal_isi + pos:]


def tulis_progres(path_xlsx, sheet, nilai_per_sel, cadangan=True):
    """Tulis volume 'minggu ini' ke sel-sel sheet Mingguan TANPA membuka-simpan dengan openpyxl
    (gambar, grafik, format tetap utuh). Excel diminta menghitung ulang saat file dibuka.
    Kembalikan path cadangan (atau None)."""
    import shutil
    import tempfile
    import zipfile
    cad = None
    if cadangan:
        folder = os.path.join(os.path.dirname(path_xlsx), "_cadangan")
        os.makedirs(folder, exist_ok=True)
        dasar, ext = os.path.splitext(os.path.basename(path_xlsx))
        cad = os.path.join(folder, f"{dasar} {dt.datetime.now():%Y%m%d-%H%M%S}{ext}")
        shutil.copy2(path_xlsx, cad)
    with zipfile.ZipFile(path_xlsx) as z:
        target = _path_sheet_xml(z, sheet)
        xml = z.read(target).decode("utf-8")
        for ref, v in nilai_per_sel.items():
            xml = _set_sel(xml, ref, v)
        wbx = z.read("xl/workbook.xml").decode("utf-8")
        if "<calcPr" in wbx:
            wbx = re.sub(r"<calcPr([^>]*?)\s*/>",
                         lambda m: "<calcPr" + re.sub(r'\sfullCalcOnLoad="[^"]*"', "", m.group(1))
                         + ' fullCalcOnLoad="1"/>', wbx, count=1)
        else:
            wbx = wbx.replace("</workbook>", '<calcPr fullCalcOnLoad="1"/></workbook>')
        fd, tmp = tempfile.mkstemp(suffix=".xlsx", dir=os.path.dirname(path_xlsx))
        os.close(fd)
        with zipfile.ZipFile(tmp, "w") as out:
            for info in z.infolist():
                data = z.read(info.filename)
                if info.filename == target:
                    data = xml.encode("utf-8")
                elif info.filename == "xl/workbook.xml":
                    data = wbx.encode("utf-8")
                out.writestr(info, data, compress_type=info.compress_type)
    try:
        os.replace(tmp, path_xlsx)
    except PermissionError:
        os.remove(tmp)
        raise SystemExit(f"File sedang dibuka di Excel, tutup dulu: {path_xlsx}")
    return cad


def hitung_ulang(path_xlsx):
    """Minta Excel (Windows) menghitung ulang & menyimpan, agar nilai rumus (kurva S, bulanan, dll.)
    langsung benar untuk dibaca aplikasi. Kembalikan True bila berhasil."""
    if not sys.platform.startswith("win"):
        return False
    try:
        import pythoncom
        import win32com.client as win32
        pythoncom.CoInitialize()
        xl = win32.DispatchEx("Excel.Application")
        xl.Visible = False
        xl.DisplayAlerts = False
        try:
            wb = xl.Workbooks.Open(os.path.abspath(path_xlsx))
            xl.CalculateFull()
            wb.Save()
            wb.Close(False)
        finally:
            xl.Quit()
        return True
    except Exception as e:
        print(f"  * Hitung ulang dengan Excel gagal: {e}. Buka file di Excel lalu Simpan sekali.")
        return False


# ----------------------------------------------------------------- cetak PDF (Excel, Windows)
BAGIAN_CETAK = [
    ("cover", "Cover", ("COVER",)),
    ("checklist", "Checklist kelengkapan", ("CHECKLIST",)),
    ("rab", "RAB", ("RAB",)),
    ("mc0", "MC-0 + backup", ("BACKUP MC-0", "BACKUP MC0", "MC O", "MC 0", "MC-0")),
    ("cco", "CCO", ("CCO",)),
    ("mc100", "MC-100 + backup", ("BACKUP MC-100", "BACKUP MC100", "MC 100", "MC-100")),
    ("kurva", "Kurva S (TS/SC)", ("TS", "SC", "SC ADD", "TS ADD", "REAL PEL", "SC REAL")),
    ("bulanan", "Laporan bulanan", ("BULANAN",)),
    ("mingguan", "Laporan mingguan", ("MINGGUAN",)),
    ("harian", "Laporan harian", ("HARIAN",)),
]


def sheet_bagian(nama_sheet, bagian):
    """Sheet-sheet workbook yang termasuk bagian ini (urut sesuai workbook)."""
    pola = dict((k, p) for k, _, p in BAGIAN_CETAK)[bagian]
    hasil = []
    for nm in nama_sheet:
        u = nm.strip().upper()
        if bagian in ("bulanan", "mingguan", "harian", "checklist", "cover"):
            ok = u.startswith(pola[0]) or (bagian == "bulanan" and u.endswith("PPK NEW"))
        else:
            ok = u in pola
        if ok:
            hasil.append(nm)
    return hasil


def cetak_pdf(path_xlsx, bagian, keluar_pdf, minggu=None):
    """Ekspor bagian-bagian laporan fisik ke satu PDF lewat Excel (Windows). minggu: daftar nomor minggu
    untuk bagian 'mingguan' (kolom minggu lain disembunyikan sementara; file asli tidak diubah)."""
    if not sys.platform.startswith("win"):
        raise SystemExit("Cetak PDF laporan fisik butuh Windows + Microsoft Excel.")
    import shutil
    import tempfile
    import pythoncom
    import win32com.client as win32
    tmpdir = tempfile.mkdtemp(prefix="cetak_fisik_")
    salinan = os.path.join(tmpdir, os.path.basename(path_xlsx))
    shutil.copy2(path_xlsx, salinan)  # bekerja pada salinan: file asli tidak tersentuh
    blok_minggu = {}
    if minggu:
        wbv = openpyxl.load_workbook(path_xlsx, data_only=True)
        for nm in wbv.sheetnames:
            if nm.strip().upper().startswith("MINGGUAN"):
                it, _, _ = baca_item_mingguan(wbv[nm])
                if it:
                    blok_minggu[nm] = {k: openpyxl.utils.column_index_from_string(m["kolom_ini"]) - 1
                                       for k, m in it[0]["minggu"].items()}
    pythoncom.CoInitialize()
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    pdfs = []
    try:
        wb = xl.Workbooks.Open(os.path.abspath(salinan))
        nama = [ws.Name for ws in wb.Worksheets]
        urut = 0
        for b in bagian:
            for nm in sheet_bagian(nama, b):
                ws = wb.Worksheets(nm)
                if ws.Visible != -1:
                    continue
                if b == "mingguan" and minggu and nm in blok_minggu:
                    kol = blok_minggu[nm]
                    pilih = [k for k in minggu if k in kol]
                    if not pilih:
                        continue
                    for k, c0 in kol.items():
                        if k not in pilih:
                            ws.Range(ws.Cells(1, c0), ws.Cells(1, c0 + 4)).EntireColumn.Hidden = True
                p = os.path.join(tmpdir, f"{urut:03d}.pdf")
                ws.ExportAsFixedFormat(0, p)
                pdfs.append(p)
                urut += 1
        wb.Close(False)
    finally:
        xl.Quit()
    if not pdfs:
        raise SystemExit("Tidak ada sheet yang cocok untuk dicetak.")
    bl.gabung_pdf([(p, None) for p in pdfs], keluar_pdf)
    shutil.rmtree(tmpdir, ignore_errors=True)
    return keluar_pdf


# ----------------------------------------------------------------- utama
def daftar_paket(folder, pilihan):
    if os.path.isfile(folder):
        nm = os.path.basename(os.path.dirname(folder))
        return [{"label": nm, "nama": nm, "data": folder}]
    proyek, base = bl.lokasi_data(folder)
    return bl.saring_paket(bl.cari_paket(proyek, "LAPORAN FISIK.xlsx", None, base), pilihan)


def main():
    ap = argparse.ArgumentParser(description="Modul Laporan Fisik: cek kesalahan & kurva S")
    ap.add_argument("folder", help="folder DATA FISIK, folder satu paket, atau file laporan fisik .xlsx")
    ap.add_argument("--cek", action="store_true", help="periksa kesalahan laporan fisik")
    ap.add_argument("--kurva-s", action="store_true", help="buat kurva S (PNG, PDF, XLSX)")
    ap.add_argument("--cetak", default="", help="cetak PDF (Windows+Excel): bagian dipisah koma, mis. "
                    "cover,rab,mc0,mc100,kurva,bulanan,mingguan,harian")
    ap.add_argument("--minggu", default="", help="minggu: 7, 5-7, 1,3,5, terakhir, semua")
    ap.add_argument("--bulan", default="terakhir", help="untuk --generate bulanan: 2, 1-3, terakhir, semua")
    ap.add_argument("--generate", default="", help="buat laporan dari template sheet laporan fisik: "
                    "harian,mingguan,bulanan,kurva (dipisah koma)")
    ap.add_argument("--ahsp", default="", help="--generate harian: file AHSP (.xlsx) untuk tenaga, bahan, alat")
    ap.add_argument("--buat-ahsp", default="", metavar="FILE",
                    help="buat template AHSP (.xlsx) berisi daftar item pekerjaan paket terpilih")
    ap.add_argument("--alat-ai", action="store_true", help="--generate harian: alat ditalar AI lokal (Ollama), "
                    "aturan bawaan sebagai cadangan")
    ap.add_argument("--model", default="", help="model AI lokal untuk --alat-ai (default dari ai_lokal)")
    ap.add_argument("--gabung-ke", action="store_true", help="--generate: tambahkan sheet hasil ke file laporan "
                    "fisik masukan (dicadangkan dulu)")
    ap.add_argument("--pisah", action="store_true", help="--generate: satu file per laporan (default digabung)")
    ap.add_argument("--tanpa-pdf", action="store_true", help="--generate: hanya Excel, tanpa PDF")
    ap.add_argument("--libur", default="", help="--generate harian: tanggal libur dipisah ';', boleh dengan "
                    "keterangan, mis. '17-08-2026=HUT RI; 25 Desember 2026=Natal'. Selain itu semua hari kerja")
    ap.add_argument("--harian-data", default="", help="--generate harian: JSON isian harian dari aplikasi "
                    "(menimpa hasil hitung tanggal itu)")
    ap.add_argument("--paket", action="append", default=[], help="hanya paket ini (boleh diulang)")
    ap.add_argument("--output", default="", help="folder hasil (default: <induk DATA FISIK>/LAPORAN FISIK)")
    a = ap.parse_args()
    if not (a.cek or a.kurva_s or a.cetak or a.generate or a.buat_ahsp):
        ap.error("pilih --cek, --kurva-s, --cetak, --generate dan/atau --buat-ahsp")
    paket = daftar_paket(os.path.abspath(a.folder), a.paket)
    paket = [p for p in paket if os.path.exists(p["data"])]
    if not paket:
        sys.exit("Tidak ada file laporan fisik .xlsx di folder itu.")
    akar = os.path.dirname(os.path.abspath(a.folder)) if os.path.isfile(a.folder) else bl.lokasi_data(a.folder)[0]
    out = a.output or os.path.join(akar, "LAPORAN FISIK")
    os.makedirs(out, exist_ok=True)
    if a.buat_ahsp:
        import ahsp as ah
        import generate_fisik as gf
        nama_item, telusur = [], {}
        for p in paket:
            d = muat(p["data"])
            _, tel, _ = gf.siapkan_ahsp(d["_wb"], d, None)
            telusur.update(tel)
            nama_item += [(n, t["satuan"]) for n, t in tel.items()]
        if os.path.exists(a.buat_ahsp):
            sys.exit(f"File sudah ada, tidak ditimpa: {a.buat_ahsp}")
        ah.buat_template(a.buat_ahsp, nama_item, telusur)
        print(f"Template AHSP ({len(set(nama_item))} item) dibuat.")
        print(f"Selesai: {a.buat_ahsp}")
        if not (a.cek or a.kurva_s or a.cetak or a.generate):
            return
    ada_galat = False
    for p in paket:
        label = p["label"] or os.path.splitext(os.path.basename(p["data"]))[0]
        print(f"== {label}: {os.path.basename(p['data'])}")
        if a.cek:
            temuan = cek(p["data"], label)
            ng = sum(1 for x in temuan if x[0] == "GALAT")
            npr = sum(1 for x in temuan if x[0] == "PERINGATAN")
            ada_galat |= ng > 0
            baris = [f"[{tk}] {lok}: {pesan}" for tk, lok, pesan in temuan]
            for b_ in baris:
                print(("  * " if not b_.startswith("[INFO]") else "    ") + b_)
            path = os.path.join(out, f"CEK LAPORAN FISIK - {label}.txt")
            with open(path, "w", encoding="utf-8") as f:
                f.write(f"Cek laporan fisik: {p['data']}\nDiperiksa: {dt.datetime.now():%d-%m-%Y %H:%M}\n"
                        f"Hasil: {ng} galat, {npr} peringatan\n\n" + "\n".join(baris) + "\n")
            print(f"  Hasil cek: {ng} galat, {npr} peringatan")
            print(f"Selesai: {path}")
        if a.kurva_s:
            d = bl.hitung(bl.baca_laporan_fisik(p["data"]), dict(bl.KONFIG_DEFAULT))
            judul = f"Kurva S — {label.title()}"
            dasar = os.path.join(out, f"Kurva S - {label}")
            gambar_kurva(d, judul, dasar + ".png", dasar + ".pdf")
            excel_kurva(d, judul, dasar + ".xlsx")
            print(f"  Kurva S: {os.path.basename(dasar)}.png / .pdf / .xlsx")
            print(f"Selesai: {dasar}.pdf")
        if a.generate:
            import generate_fisik as gf
            if a.harian_data and os.path.exists(a.harian_data):
                import json as _json
                with open(a.harian_data, encoding="utf-8") as f_:
                    gf.HARIAN_TIMPA = _json.load(f_)
                print(f"  isian harian dari aplikasi: {len(gf.HARIAN_TIMPA)} hari")
            jenis = [x.strip().lower() for x in a.generate.split(",") if x.strip()]
            salah = [x for x in jenis if x not in ("harian", "mingguan", "bulanan", "kurva")]
            if salah:
                sys.exit("Jenis tidak dikenal: " + ", ".join(salah) + " (pilihan: harian, mingguan, bulanan, kurva)")
            ai = None
            if a.alat_ai and "harian" in jenis:
                import ai_lokal
                ai = ai_lokal.AI("ollama", a.model or "qwen3:4b-instruct", timeout=90)
                ok, pesan = ai.siap()
                if not ok:
                    print(f"  * {pesan} — alat memakai aturan bawaan.")
                    ai = None
            hasil = gf.generate(p["data"], label, jenis, a.minggu or "terakhir", a.bulan or "terakhir",
                                gabung=not a.pisah, pdf=not a.tanpa_pdf, libur=gf.baca_libur(a.libur), out_dir=out,
                                ahsp_path=a.ahsp or None, ai=ai, link=bool(a.gabung_ke))
            if a.gabung_ke:  # tambahkan sheet hasil ke file laporan fisik itu sendiri
                import kantor
                for h in hasil:
                    if h.lower().endswith(".xlsx"):
                        wb_h = openpyxl.load_workbook(h)
                        # sheet tersembunyi = sheet bantu rujukan (Database / Mingguan), sudah ada di file tujuan
                        sheets = [ws.title for ws in wb_h.worksheets if ws.sheet_state == "visible"]
                        kantor.gabung_ke(p["data"], h, sheets)
                print(f"Selesai: {p['data']}")
        if a.cetak:
            bagian = [x.strip().lower() for x in a.cetak.split(",") if x.strip()]
            salah = [x for x in bagian if x not in dict((k, 0) for k, _, _ in BAGIAN_CETAK)]
            if salah:
                sys.exit("Bagian tidak dikenal: " + ", ".join(salah))
            mg = None
            if "mingguan" in bagian and a.minggu and a.minggu.lower() != "semua":
                mg = bl.pilih_periode(a.minggu, minggu_tersedia(p["data"]).keys())
            nama_pdf = "Laporan Fisik " + (f"minggu {bl.teks_periode(mg)} " if mg else "") + f"{label}.pdf"
            keluar = os.path.join(out, nama_pdf)
            cetak_pdf(p["data"], bagian, keluar, mg)
            print(f"Selesai: {keluar}")
    if ada_galat:
        print("\nAda GALAT pada laporan fisik — periksa daftar di atas.")


if __name__ == "__main__":
    main()
