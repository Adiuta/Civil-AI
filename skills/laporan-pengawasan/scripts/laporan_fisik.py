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
    item, parent, kelompok = [], None, None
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
            kelompok, parent = b, None
            continue
        if not isinstance(bobot, (int, float)) or not bobot:
            if txt(c_) and txt(c_) not in ("0", "-"):
                parent = txt(c_)
            continue
        x = {"baris": r, "no": b, "nama": bl.nama_item(c_, d_, parent), "kelompok": kelompok,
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
    ap.add_argument("--paket", action="append", default=[], help="hanya paket ini (boleh diulang)")
    ap.add_argument("--output", default="", help="folder hasil (default: <induk DATA FISIK>/LAPORAN FISIK)")
    a = ap.parse_args()
    if not (a.cek or a.kurva_s):
        ap.error("pilih --cek dan/atau --kurva-s")
    paket = daftar_paket(os.path.abspath(a.folder), a.paket)
    paket = [p for p in paket if os.path.exists(p["data"])]
    if not paket:
        sys.exit("Tidak ada file laporan fisik .xlsx di folder itu.")
    akar = os.path.dirname(os.path.abspath(a.folder)) if os.path.isfile(a.folder) else bl.lokasi_data(a.folder)[0]
    out = a.output or os.path.join(akar, "LAPORAN FISIK")
    os.makedirs(out, exist_ok=True)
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
    if ada_galat:
        print("\nAda GALAT pada laporan fisik — periksa daftar di atas.")


if __name__ == "__main__":
    main()
