#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Membuat PRESENTASI (PowerPoint) laporan pengawasan MINGGUAN atau BULANAN dari data yang sama
dengan buat_laporan.py (laporan fisik kontraktor di DATA FISIK/, form DATA KONTRAK PENGAWASAN.txt,
konfigurasi_laporan.json, gambar di src/ dan folder paket).

Pemakaian:
    python buat_ppt.py "<folder proyek>" --mingguan 7
    python buat_ppt.py "<folder proyek>" --mingguan terakhir
    python buat_ppt.py "<folder proyek>" --bulanan 2 --paket "MENANGA"
    python buat_ppt.py "<folder proyek>" --mingguan 7 --ai ollama --model qwen3:4b-instruct
    python buat_ppt.py "<folder proyek>" --daftar        (lihat minggu/bulan yang tersedia)

Semua angka dihitung script. AI lokal (opsional) hanya menulis paragraf narasi; jika AI mati
atau menulis angka di luar data, dipakai kalimat baku.

Butuh: python-pptx, openpyxl, pillow  (pip install --user python-pptx openpyxl pillow)
Jalan di Windows maupun Linux/Mac; tidak butuh Microsoft Office.
"""
import argparse
import io
import json
import os
import sys
import warnings

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import buat_laporan as bl  # noqa: E402  (fungsi baca data & aturan jadwal yang sama)
from ai_lokal import AI  # noqa: E402

from PIL import Image  # noqa: E402
from pptx import Presentation  # noqa: E402
from pptx.chart.data import CategoryChartData  # noqa: E402
from pptx.dml.color import RGBColor  # noqa: E402
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_MARKER_STYLE  # noqa: E402
from pptx.enum.shapes import MSO_SHAPE  # noqa: E402
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN  # noqa: E402
from pptx.util import Inches, Pt  # noqa: E402

ROMAWI = bl.ROMAWI

# ----------------------------------------------------------------- gaya
NAVY = RGBColor(0x1F, 0x38, 0x64)
BIRU = RGBColor(0x2E, 0x75, 0xB6)
ABU = RGBColor(0x59, 0x59, 0x59)
ABU_MUDA = RGBColor(0xF2, 0xF4, 0xF7)
GARIS = RGBColor(0xD0, 0xD5, 0xDD)
HIJAU = RGBColor(0x2E, 0x7D, 0x32)
MERAH = RGBColor(0xC6, 0x28, 0x28)
ORANYE = RGBColor(0xE0, 0x8A, 0x00)
PUTIH = RGBColor(0xFF, 0xFF, 0xFF)
HITAM = RGBColor(0x26, 0x26, 0x26)

LEBAR, TINGGI = Inches(13.333), Inches(7.5)
MARGIN = Inches(0.5)
FONT = "Calibri"


def angka(x, dec=3):
    """45.1234 -> '45,123' (format Indonesia, sama dengan laporan Excel)."""
    return bl.pct(x, dec)


def tanda(x):
    return ("+" if x > 0.0005 else "") + angka(x)


def warna_dev(x):
    return HIJAU if x > 0.0005 else (MERAH if x < -0.0005 else ABU)


def status_dev(x, selesai):
    if selesai:
        return "Selesai 100%"
    if x > 0.0005:
        return "Lebih cepat dari rencana"
    if x < -0.0005:
        return "Terlambat dari rencana" if x < -5 else "Sedikit di bawah rencana"
    return "Sesuai rencana"


# ----------------------------------------------------------------- data periode
def info_mingguan(d, cfg, k, src):
    """Ringkasan satu paket pada minggu ke-k (1-based). Aturan sama dengan sheet M (k)."""
    n_real = len(d["real"])
    nw = len(d["minggu"])
    if k > nw:
        k = nw
    kk = min(k, n_real)                    # minggu realisasi yang dipakai
    kel, renc = bl.jadwal_untuk(d, k)
    rencana = renc[k - 1] if k - 1 < len(renc) else 100.0
    rw = d["real"][kk - 1]
    lalu = d["real"][kk - 2]["total"] if kk > 1 else 0.0
    if k < nw:
        _, renc_next = bl.jadwal_untuk(d, k + 1)
        rencana_next = renc_next[k] if k < len(renc_next) else 100.0
    else:
        rencana_next = None
    w = d["minggu"][k - 1]
    diawasi = (cfg.get("pekerjaan_diawasi") or {}).get(str(k))
    if k > n_real:
        dikerjakan = []
    elif isinstance(diawasi, str):
        dikerjakan = [x.strip(" -") for x in diawasi.splitlines() if x.strip(" -")]
    else:
        dikerjakan = list(dict.fromkeys(diawasi or rw["dikerjakan"]))
    catatan = (cfg.get("catatan_mingguan") or {})
    return {
        "jenis": "Minggu", "no": k, "rom": ROMAWI[k],
        "mulai": w["mulai"], "sampai": w["sampai"], "periode": bl.periode(w["mulai"], w["sampai"]),
        "rencana": rencana, "realisasi": rw["total"], "deviasi": rw["total"] - rencana,
        "progres_periode": (rw["total"] - lalu) if k <= n_real else 0.0,
        "rencana_next": rencana_next, "label_next": "minggu berikutnya",
        "kelompok": [{"no": g["no"], "nama": g["nama"], "bobot": sum(g["minggu"]),
                      "progres": rw["group"].get(g["no"], 0.0)} for g in kel],
        "dikerjakan": dikerjakan,
        "catatan": catatan.get(str(k)) or catatan.get("default") or "",
        "foto": bl.foto_minggu(src, k) if k <= n_real else [],
        "minggu_kurva": k, "kk": kk,
        "terpakai": (min(w["sampai"], d["tgl_akhir"]) - d["tglspk"]).days + 1,
        "selesai": rw["total"] >= 99.999,
        "sudah_selesai_sebelumnya": k > n_real,
    }


def info_bulanan(d, cfg, b, src):
    """Ringkasan satu paket pada bulan ke-b. Aturan sama dengan sheet B (b)."""
    n_real = len(d["real"])
    if b > len(d["bulan"]):
        b = len(d["bulan"])
    info = d["bulan"][b - 1]
    jadwal = [i for i, w in enumerate(d["minggu"]) if info["mulai"] <= w["mulai"] <= info["sampai"]]
    real = [i for i in jadwal if i < n_real]
    sudah = False
    if not real:  # paket sudah selesai sebelum bulan ini -> pakai kondisi akhir
        real, sudah = [n_real - 1], True
    akhir = d["real"][real[-1]]
    i_renc = jadwal[-1] if jadwal else real[-1]
    kel, _ = bl.jadwal_untuk(d, real[-1] + 1)
    _, renc = bl.jadwal_untuk(d, i_renc + 1)
    rencana = renc[i_renc] if i_renc < len(renc) else 100.0
    sebelum = [i for i in range(n_real) if d["minggu"][i]["mulai"] < info["mulai"]]
    lalu = d["real"][sebelum[-1]]["total"] if sebelum else 0.0
    rencana_next, label_next = None, "bulan berikutnya"
    if b < len(d["bulan"]):
        nb = d["bulan"][b]
        j_next = [i for i, w in enumerate(d["minggu"]) if nb["mulai"] <= w["mulai"] <= nb["sampai"]]
        if j_next:
            _, rn = bl.jadwal_untuk(d, j_next[-1] + 1)
            rencana_next = rn[j_next[-1]] if j_next[-1] < len(rn) else 100.0
        label_next = f"Bulan ke-{ROMAWI[b + 1]}"
    item = []
    if not sudah:
        for i in real:
            item += d["real"][i]["dikerjakan"]
    per_minggu = [bl.foto_minggu(src, i + 1) for i in real] if not sudah else []
    foto = []
    while len(foto) < 4 and any(per_minggu):
        for lst in per_minggu:
            if lst and len(foto) < 4:
                foto.append(lst.pop(0))
    cat_b = (cfg.get("catatan_bulanan") or {}).get(str(b))
    cat_m = (cfg.get("catatan_mingguan") or {}).get("default")
    return {
        "jenis": "Bulan", "no": b, "rom": ROMAWI[b],
        "mulai": info["mulai"], "sampai": info["sampai"], "periode": bl.periode(info["mulai"], info["sampai"]),
        "rencana": rencana, "realisasi": akhir["total"], "deviasi": akhir["total"] - rencana,
        "progres_periode": 0.0 if sudah else akhir["total"] - lalu,
        "rencana_next": rencana_next, "label_next": label_next,
        "kelompok": [{"no": g["no"], "nama": g["nama"], "bobot": sum(g["minggu"]),
                      "progres": akhir["group"].get(g["no"], 0.0)} for g in kel],
        "dikerjakan": list(dict.fromkeys(item)),
        "catatan": cat_b or cat_m or "",
        "foto": foto,
        "minggu_kurva": i_renc + 1, "kk": real[-1] + 1,
        "terpakai": (min(info["sampai"], d["tgl_akhir"]) - d["tglspk"]).days + 1,
        "selesai": akhir["total"] >= 99.999,
        "sudah_selesai_sebelumnya": sudah,
    }


# ----------------------------------------------------------------- narasi
def fakta_paket(nama, d, p):
    f = [
        f"Paket pekerjaan: {nama}",
        f"Penyedia jasa (kontraktor): {d.get('kontraktor', '')}",
        f"Periode laporan: {p['jenis']} ke-{p['rom']} / ke-{p['no']} ({p['periode']})",
        f"Rencana progres kumulatif: {angka(p['rencana'])}%",
        f"Realisasi progres kumulatif: {angka(p['realisasi'])}%",
        f"Deviasi: {tanda(p['deviasi'])}% ({status_dev(p['deviasi'], p['selesai']).lower()})",
    ]
    if not p["sudah_selesai_sebelumnya"]:
        f.append(f"Progres yang dicapai pada {p['jenis'].lower()} ini: {angka(p['progres_periode'])}%")
    if p["rencana_next"] is not None and not p["selesai"]:
        f.append(f"Rencana progres kumulatif {p['label_next']}: {angka(p['rencana_next'])}%")
    if p["selesai"]:
        f.append(f"Pekerjaan fisik telah selesai 100% pada Minggu ke-{d['minggu_selesai']} "
                 f"(periode {d['periode_selesai']})")
    if p["dikerjakan"]:
        f.append("Pekerjaan yang dilaksanakan: " + "; ".join(p["dikerjakan"][:8]))
    if p["catatan"]:
        f.append("Catatan pengawas: " + p["catatan"])
    if p["deviasi"] < -0.0005 and not p["selesai"]:
        f.append(f"Arahan pengawas (WAJIB ditulis karena deviasi negatif {angka(p['deviasi'])}%): penyedia jasa "
                 "diinstruksikan MENAMBAH TENAGA KERJA (tukang & pekerja) dan mengatur ulang WAKTU KERJA "
                 "(penjadwalan ulang, lembur / shift) supaya keterlambatan terkejar pada periode berikutnya")
    return f


def narasi_baku(nama, d, p):
    j = p["jenis"].lower()
    if p["sudah_selesai_sebelumnya"]:
        return (f"Pekerjaan {nama} telah selesai 100% pada Minggu ke-{d['minggu_selesai']} "
                f"(periode {d['periode_selesai']}), sehingga pada {j} ke-{p['rom']} tidak ada lagi "
                f"kegiatan fisik yang diawasi.")
    s = (f"Sampai dengan {j} ke-{p['rom']} (periode {p['periode']}), realisasi progres fisik {nama} "
         f"mencapai {angka(p['realisasi'])}% terhadap rencana {angka(p['rencana'])}%")
    dev = p["deviasi"]
    if dev > 0.0005:
        s += f", sehingga terdapat deviasi positif sebesar {tanda(dev)}% (lebih cepat dari jadwal)."
    elif dev < -0.0005:
        s += f", sehingga terdapat deviasi negatif sebesar {angka(dev)}% (terlambat dari jadwal)."
    else:
        s += ", sesuai dengan rencana."
    s += f" Progres yang dicapai pada {j} ini sebesar {angka(p['progres_periode'])}%."
    if p["selesai"]:
        s += " Seluruh pekerjaan fisik telah selesai 100%."
    elif p["rencana_next"] is not None:
        s += f" Rencana progres kumulatif {p['label_next']} adalah {angka(p['rencana_next'])}%."
    if dev < -0.0005 and not p["selesai"]:
        s += (" Untuk mengejar keterlambatan, penyedia jasa diinstruksikan menambah tenaga kerja (tukang dan "
              "pekerja) serta mengatur ulang waktu kerja (penjadwalan ulang, lembur atau shift).")
    return s


# ----------------------------------------------------------------- helper slide
def teks(slide, x, y, w, h, isi, ukuran=14, tebal=False, warna=HITAM, rata=PP_ALIGN.LEFT,
         anchor=MSO_ANCHOR.TOP, miring=False):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Inches(0.05)
    baris = isi if isinstance(isi, list) else [isi]
    for i, b in enumerate(baris):
        par = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        par.alignment = rata
        r = par.add_run()
        r.text = b
        f = r.font
        f.size, f.bold, f.italic, f.name = Pt(ukuran), tebal, miring, FONT
        f.color.rgb = warna
    return tb


def kotak_isi(slide, x, y, w, h, warna=ABU_MUDA, garis=None):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, h)
    s.fill.solid()
    s.fill.fore_color.rgb = warna
    if garis:
        s.line.color.rgb = garis
        s.line.width = Pt(0.75)
    else:
        s.line.fill.background()
    s.shadow.inherit = False
    return s


def gambar_muat(slide, path, x, y, w, h, maks_px=1600):
    """Pasang gambar sebesar mungkin di dalam kotak (x,y,w,h) tanpa melewati batas.
    Foto besar diperkecil dulu supaya file PPT tidak membengkak."""
    with Image.open(path) as im:
        if im.mode in ("RGBA", "LA", "P"):  # transparan -> latar putih (bukan warna acak)
            im = im.convert("RGBA")
            dasar = Image.new("RGB", im.size, (255, 255, 255))
            dasar.paste(im, mask=im.split()[-1])
            im = dasar
        elif im.mode not in ("RGB", "L"):
            im = im.convert("RGB")
        try:
            from PIL import ImageOps
            im = ImageOps.exif_transpose(im)
        except Exception:
            pass
        im.thumbnail((maks_px, maks_px))
        iw, ih = im.size
        buf = io.BytesIO()
        im.save(buf, "JPEG" if path.lower().endswith((".jpg", ".jpeg")) else "PNG", quality=85)
    buf.seek(0)
    r = min(w / iw, h / ih)
    gw, gh = int(iw * r), int(ih * r)
    return slide.shapes.add_picture(buf, x + (w - gw) // 2, y + (h - gh) // 2, gw, gh)


class Deck:
    def __init__(self, template, konsultan, logo):
        self.prs = Presentation(template) if template else Presentation()
        if not template:
            self.prs.slide_width, self.prs.slide_height = LEBAR, TINGGI
        self.W, self.H = self.prs.slide_width, self.prs.slide_height
        self.layout = next((l for l in self.prs.slide_layouts if l.name.lower() in ("blank", "kosong")),
                           self.prs.slide_layouts[len(self.prs.slide_layouts) - 1 if template else 6])
        self.konsultan, self.logo, self.n = konsultan, logo, 0

    def slide(self, judul, sub=""):
        s = self.prs.slides.add_slide(self.layout)
        for ph in list(s.placeholders):
            ph._element.getparent().remove(ph._element)
        self.n += 1
        kotak_isi(s, 0, 0, self.W, Inches(0.95), NAVY)
        kotak_isi(s, 0, Inches(0.95), self.W, Inches(0.06), BIRU)
        teks(s, MARGIN, Inches(0.12), self.W - 2 * MARGIN - Inches(1.5), Inches(0.5), judul, 26, True, PUTIH)
        if sub:
            teks(s, MARGIN, Inches(0.55), self.W - 2 * MARGIN - Inches(1.5), Inches(0.35), sub, 13, False,
                 RGBColor(0xDD, 0xE6, 0xF3))
        # kaki halaman
        y = self.H - Inches(0.42)
        s.shapes.add_connector(1, MARGIN, y, self.W - MARGIN, y).line.color.rgb = GARIS
        teks(s, MARGIN, y + Inches(0.04), Inches(8), Inches(0.3), self.konsultan, 10, False, ABU)
        teks(s, self.W - MARGIN - Inches(1), y + Inches(0.04), Inches(1), Inches(0.3), str(self.n), 10,
             False, ABU, PP_ALIGN.RIGHT)
        return s

    def simpan(self, path):
        self.prs.save(path)


def tabel(slide, x, y, w, baris, lebar_kolom, tinggi_baris=Inches(0.36), ukuran=12, header=True,
          rata_kanan=()):
    t = slide.shapes.add_table(len(baris), len(baris[0]), x, y, w, tinggi_baris * len(baris)).table
    total = sum(lebar_kolom)
    for j, lk in enumerate(lebar_kolom):
        t.columns[j].width = int(w * lk / total)
    for i, row in enumerate(baris):
        t.rows[i].height = tinggi_baris
        for j, v in enumerate(row):
            c = t.cell(i, j)
            c.text = "" if v is None else str(v)
            c.margin_left = c.margin_right = Inches(0.06)
            c.margin_top = c.margin_bottom = Inches(0.02)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = c.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.RIGHT if (j in rata_kanan and i > 0) else (
                PP_ALIGN.CENTER if (header and i == 0) else PP_ALIGN.LEFT)
            for r in p.runs:
                r.font.size, r.font.name = Pt(ukuran), FONT
                r.font.bold = header and i == 0
                r.font.color.rgb = PUTIH if (header and i == 0) else HITAM
            c.fill.solid()
            c.fill.fore_color.rgb = NAVY if (header and i == 0) else (ABU_MUDA if i % 2 == 0 else PUTIH)
    return t


def kartu(slide, x, y, w, h, label, nilai, warna=NAVY, ket=""):
    kotak_isi(slide, x, y, w, h, PUTIH, GARIS)
    kotak_isi(slide, x, y, Inches(0.08), h, warna)
    teks(slide, x + Inches(0.2), y + Inches(0.1), w - Inches(0.3), Inches(0.35), label, 13, False, ABU)
    teks(slide, x + Inches(0.2), y + Inches(0.42), w - Inches(0.3), Inches(0.7), nilai, 32, True, warna)
    if ket:
        teks(slide, x + Inches(0.2), y + h - Inches(0.42), w - Inches(0.3), Inches(0.35), ket, 11, False, ABU)


# ----------------------------------------------------------------- slide-slide
def slide_cover(deck, cfg, jenis, p0, paket, logo_k, logo_o):
    s = deck.prs.slides.add_slide(deck.layout)
    for ph in list(s.placeholders):
        ph._element.getparent().remove(ph._element)
    deck.n += 1
    W, H = deck.W, deck.H
    if logo_o:
        gambar_muat(s, logo_o, MARGIN, Inches(0.3), W - 2 * MARGIN, Inches(1.25))
    kotak_isi(s, 0, Inches(1.8), W, Inches(3.3), NAVY)
    kotak_isi(s, 0, Inches(5.1), W, Inches(0.08), BIRU)
    teks(s, MARGIN, Inches(2.0), W - 2 * MARGIN, Inches(0.6), f"LAPORAN PENGAWASAN {jenis.upper()}", 34, True,
         PUTIH, PP_ALIGN.CENTER)
    teks(s, MARGIN, Inches(2.65), W - 2 * MARGIN, Inches(0.5),
         f"{p0['jenis'].upper()} KE-{p0['rom']}  •  {p0['periode']}", 20, False, RGBColor(0xDD, 0xE6, 0xF3),
         PP_ALIGN.CENTER)
    iu = cfg.get("informasi_umum") or {}
    pekerjaan = " ".join((iu.get("pekerjaan") or "").split()) or paket[0]["d"]["pekerjaan"]
    teks(s, Inches(1), Inches(3.3), W - Inches(2), Inches(1.0), pekerjaan, 15, False, PUTIH, PP_ALIGN.CENTER)
    nama_paket = ", ".join(pk["label"].title() for pk in paket if pk["label"])
    if nama_paket:
        teks(s, Inches(1), Inches(4.35), W - Inches(2), Inches(0.5), f"Paket fisik: {nama_paket}", 14, True,
             PUTIH, PP_ALIGN.CENTER)
    if logo_k:
        gambar_muat(s, logo_k, Inches(3.9), Inches(5.55), Inches(5.5), Inches(1.0))
    tahun = iu.get("tahun") or paket[0]["d"]["tahun"]
    teks(s, MARGIN, H - Inches(0.75), W - 2 * MARGIN, Inches(0.4),
         f"{iu.get('pemberi_tugas') or paket[0]['d'].get('opd', '')}  •  Tahun Anggaran {tahun}", 12, False, ABU,
         PP_ALIGN.CENTER)


def slide_ringkasan(deck, data, p_judul):
    s = deck.slide("Ringkasan Progres Seluruh Paket", f"{p_judul['jenis']} ke-{p_judul['rom']} • {p_judul['periode']}")
    baris = [["Paket", "Penyedia Jasa", "Rencana (%)", "Realisasi (%)", "Deviasi (%)", "Status"]]
    for nama, pk, p in data:
        baris.append([nama, pk["d"].get("kontraktor", ""), angka(p["rencana"]), angka(p["realisasi"]),
                      tanda(p["deviasi"]), status_dev(p["deviasi"], p["selesai"])])
    t = tabel(s, MARGIN, Inches(1.4), deck.W - 2 * MARGIN, baris, [3, 3.2, 1.5, 1.5, 1.5, 2.3],
              Inches(0.5), 14, rata_kanan=(2, 3, 4))
    for i, (_, _, p) in enumerate(data, 1):
        for r in t.cell(i, 4).text_frame.paragraphs[0].runs + t.cell(i, 5).text_frame.paragraphs[0].runs:
            r.font.color.rgb, r.font.bold = warna_dev(p["deviasi"]) if not p["selesai"] else HIJAU, True


def slide_info(deck, nama, d, cfg, src):
    s = deck.slide(f"Informasi Paket — {nama}", d.get("kontraktor", ""))
    baris = [
        ["Pekerjaan", " ".join(d["pekerjaan"].split())],
        ["Lokasi", bl.txt(d.get("lokasi"))],
        ["Penyedia Jasa", d.get("kontraktor", "")],
        ["No. SPK", bl.txt(d.get("nospk"))],
        ["Tanggal SPK", bl.tgl_id(d["tglspk"])],
        ["Nilai Kontrak", bl.rupiah(d["nilai"])],
        ["Waktu Pelaksanaan", f"{d['waktu']} hari kalender ({bl.tgl_id(d['tglspk'])} s/d {bl.tgl_id(d['tgl_akhir'])})"],
        ["Konsultan Pengawas", (cfg.get("informasi_umum") or {}).get("konsultan") or d.get("konsultan", "")],
        ["PPK / PPTK", f"{bl.txt(d.get('ppk'))} / {bl.txt(d.get('pptk'))}"],
    ]
    if d.get("ts_kontrak"):
        baris.append(["Addendum", f"Re-schedule berlaku mulai Minggu ke-{ROMAWI[min(d['minggu_add'])]}"])
    peta = bl.cari_gambar_di(src, "peta_lokasi") or bl.cari_gambar_di(src, "1_denah")
    lebar_tabel = Inches(7.6) if peta else deck.W - 2 * MARGIN
    tabel(s, MARGIN, Inches(1.35), lebar_tabel, baris, [1.6, 4.4], Inches(0.5), 13, header=False)
    if peta:
        x = MARGIN + lebar_tabel + Inches(0.3)
        w = deck.W - x - MARGIN
        kotak_isi(s, x, Inches(1.35), w, Inches(5.2), PUTIH, GARIS)
        gambar_muat(s, peta, x + Inches(0.08), Inches(1.43), w - Inches(0.16), Inches(5.04))


def slide_progres(deck, nama, d, p, narasi, sumber):
    s = deck.slide(f"Progres Fisik — {nama}", f"{p['jenis']} ke-{p['rom']} • {p['periode']}")
    lw = (deck.W - 2 * MARGIN - Inches(0.6)) / 4
    y = Inches(1.35)
    kartu(s, MARGIN, y, lw, Inches(1.55), "Rencana kumulatif", f"{angka(p['rencana'])}%", NAVY)
    kartu(s, MARGIN + (lw + Inches(0.2)), y, lw, Inches(1.55), "Realisasi kumulatif",
          f"{angka(p['realisasi'])}%", BIRU)
    kartu(s, MARGIN + 2 * (lw + Inches(0.2)), y, lw, Inches(1.55), "Deviasi", f"{tanda(p['deviasi'])}%",
          warna_dev(p["deviasi"]) if not p["selesai"] else HIJAU, status_dev(p["deviasi"], p["selesai"]))
    kartu(s, MARGIN + 3 * (lw + Inches(0.2)), y, lw, Inches(1.55), f"Progres {p['jenis'].lower()} ini",
          f"{angka(p['progres_periode'])}%", ORANYE)
    # baris info waktu
    y2 = Inches(3.1)
    sisa = max(d["waktu"] - p["terpakai"], 0)
    info = [f"Waktu terpakai: {p['terpakai']} dari {d['waktu']} hari (sisa {sisa} hari)"]
    if p["rencana_next"] is not None and not p["selesai"]:
        info.append(f"Rencana kumulatif {p['label_next']}: {angka(p['rencana_next'])}%")
    if d.get("ts_kontrak"):
        info.append("Jadwal: " + ("addendum (re-schedule)" if p["minggu_kurva"] >= min(d["minggu_add"])
                                  else "kontrak awal"))
    teks(s, MARGIN, y2, deck.W - 2 * MARGIN, Inches(0.4), "   •   ".join(info), 13, False, ABU)
    # waktu bar
    yb = Inches(3.55)
    kotak_isi(s, MARGIN, yb, deck.W - 2 * MARGIN, Inches(0.14), GARIS)
    frac = min(p["terpakai"] / d["waktu"], 1) if d["waktu"] else 0
    if frac > 0:
        kotak_isi(s, MARGIN, yb, int((deck.W - 2 * MARGIN) * frac), Inches(0.14), BIRU)
    # narasi
    kotak_isi(s, MARGIN, Inches(4.0), deck.W - 2 * MARGIN, Inches(2.75), ABU_MUDA)
    teks(s, MARGIN + Inches(0.2), Inches(4.1), Inches(4), Inches(0.35), "Uraian", 14, True, NAVY)
    teks(s, MARGIN + Inches(0.2), Inches(4.5), deck.W - 2 * MARGIN - Inches(0.4), Inches(2.2), narasi, 15)
    if sumber == "ai":
        teks(s, deck.W - MARGIN - Inches(4.2), Inches(4.1), Inches(4), Inches(0.3),
             "narasi disusun AI lokal — periksa sebelum dipresentasikan", 9, False, ABU, PP_ALIGN.RIGHT, miring=True)


def slide_kurva(deck, nama, d, p):
    if not d.get("minggu"):
        return
    s = deck.slide(f"Kurva S — {nama}", f"Rencana vs realisasi kumulatif s/d {p['jenis'].lower()} ke-{p['rom']}")
    nw = len(d["minggu"])
    cd = CategoryChartData()
    cd.categories = [w["rom"] for w in d["minggu"]]
    _, renc = bl.jadwal_untuk(d, p["minggu_kurva"])
    if d.get("ts_kontrak"):
        cd.add_series("Rencana kontrak awal", [round(v, 3) for v in d["rencana_kum_kontrak"][:nw]])
        cd.add_series("Rencana addendum", [round(v, 3) for v in d["rencana_kum"][:nw]])
    else:
        cd.add_series("Rencana", [round(v, 3) for v in renc[:nw]])
    kk = p["kk"]
    cd.add_series("Realisasi", [round(d["real"][i]["total"], 3) if i < kk else None for i in range(nw)])
    x, y, w, h = MARGIN, Inches(1.25), deck.W - 2 * MARGIN, Inches(5.7)
    ch = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, x, y, w, h, cd).chart
    ch.has_legend = True
    ch.legend.position = XL_LEGEND_POSITION.BOTTOM
    ch.legend.include_in_layout = False
    ch.legend.font.size = Pt(13)
    va = ch.value_axis
    va.minimum_scale, va.maximum_scale, va.major_unit = 0, 100, 10
    va.has_major_gridlines = True
    va.major_gridlines.format.line.color.rgb = GARIS
    va.tick_labels.font.size = Pt(12)
    va.tick_labels.number_format = '0"%"'
    va.tick_labels.number_format_is_linked = False
    ca = ch.category_axis
    ca.tick_labels.font.size = Pt(12)
    ca.has_title = True
    ca.axis_title.text_frame.text = "Minggu ke-"
    ca.axis_title.text_frame.paragraphs[0].runs[0].font.size = Pt(12)
    warna = ([RGBColor(0xA6, 0xA6, 0xA6), NAVY] if d.get("ts_kontrak") else [NAVY]) + [ORANYE]
    for ser, wr in zip(ch.plots[0].series, warna):
        ser.format.line.color.rgb = wr
        ser.format.line.width = Pt(2.75)
        ser.smooth = False
        ser.marker.style = XL_MARKER_STYLE.CIRCLE
        ser.marker.size = 6
        ser.marker.format.fill.solid()
        ser.marker.format.fill.fore_color.rgb = wr
        ser.marker.format.line.color.rgb = wr
    # penanda periode laporan
    # ringkasan angka di pojok kiri atas area grafik (bagian yang selalu kosong pada kurva S)
    kotak_isi(s, MARGIN + Inches(1.0), Inches(1.45), Inches(3.6), Inches(0.75), PUTIH, GARIS)
    teks(s, MARGIN + Inches(1.1), Inches(1.5), Inches(3.4), Inches(0.65),
         [f"Rencana: {angka(p['rencana'])}%", f"Realisasi: {angka(p['realisasi'])}%  ({tanda(p['deviasi'])}%)"],
         12, True, NAVY)


def slide_kelompok(deck, nama, p):
    if not p.get("kelompok"):
        return
    s = deck.slide(f"Progres per Kelompok Pekerjaan — {nama}", f"{p['jenis']} ke-{p['rom']} • {p['periode']}")
    baris = [["No", "Uraian Pekerjaan", "Bobot (%)", "Progres (%)", "Capaian"]]
    tb, tp = 0.0, 0.0
    for g in p["kelompok"]:
        cap = (g["progres"] / g["bobot"] * 100) if g["bobot"] > 0 else 0
        baris.append([g["no"], g["nama"], angka(g["bobot"]), angka(g["progres"]), f"{angka(cap, 1)}%"])
        tb += g["bobot"]; tp += g["progres"]
    baris.append(["", "JUMLAH", angka(tb), angka(tp), f"{angka(tp / tb * 100 if tb else 0, 1)}%"])
    lebar = Inches(7.4)
    ukuran = 13 if len(baris) <= 9 else 11
    tinggi = Inches(0.45) if len(baris) <= 9 else Inches(0.36)
    t = tabel(s, MARGIN, Inches(1.35), lebar, baris, [0.6, 4.2, 1.2, 1.2, 1.1], tinggi, ukuran,
              rata_kanan=(2, 3, 4))
    for j in range(5):
        for r in t.cell(len(baris) - 1, j).text_frame.paragraphs[0].runs:
            r.font.bold = True
    # grafik batang bobot vs progres
    cd = CategoryChartData()
    cd.categories = [g["no"] for g in p["kelompok"]]
    cd.add_series("Bobot", [round(g["bobot"], 3) for g in p["kelompok"]])
    cd.add_series("Progres", [round(g["progres"], 3) for g in p["kelompok"]])
    x = MARGIN + lebar + Inches(0.3)
    ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, x, Inches(1.3), deck.W - x - MARGIN, Inches(5.4),
                            cd).chart
    ch.has_legend = True
    ch.legend.position = XL_LEGEND_POSITION.BOTTOM
    ch.legend.include_in_layout = False
    ch.legend.font.size = Pt(12)
    ch.value_axis.has_major_gridlines = True
    ch.value_axis.major_gridlines.format.line.color.rgb = GARIS
    ch.value_axis.tick_labels.font.size = Pt(11)
    ch.category_axis.tick_labels.font.size = Pt(12)
    for ser, wr in zip(ch.plots[0].series, (RGBColor(0xA6, 0xB8, 0xD4), BIRU)):
        ser.format.fill.solid()
        ser.format.fill.fore_color.rgb = wr
    ch.plots[0].gap_width = 60


def slide_kegiatan(deck, nama, d, p, kendala):
    s = deck.slide(f"Kegiatan & Catatan Pengawasan — {nama}", f"{p['jenis']} ke-{p['rom']} • {p['periode']}")
    kol = (deck.W - 2 * MARGIN - Inches(0.3)) / 2
    kotak_isi(s, MARGIN, Inches(1.35), kol, Inches(5.4), ABU_MUDA)
    teks(s, MARGIN + Inches(0.2), Inches(1.45), kol - Inches(0.4), Inches(0.4),
         f"Pekerjaan yang dilaksanakan {p['jenis'].lower()} ini", 16, True, NAVY)
    if p["sudah_selesai_sebelumnya"]:
        isi = [f"Pekerjaan telah selesai pada Minggu ke-{d['minggu_selesai']}."]
    else:
        isi = ["• " + x for x in p["dikerjakan"][:12]] or ["• -"]
        if len(p["dikerjakan"]) > 12:
            isi.append(f"• … dan {len(p['dikerjakan']) - 12} item lainnya")
    teks(s, MARGIN + Inches(0.2), Inches(1.95), kol - Inches(0.4), Inches(4.7), isi,
         14 if len(isi) <= 8 else 12)
    x2 = MARGIN + kol + Inches(0.3)
    kotak_isi(s, x2, Inches(1.35), kol, Inches(5.4), ABU_MUDA)
    teks(s, x2 + Inches(0.2), Inches(1.45), kol - Inches(0.4), Inches(0.4), "Catatan & rekomendasi pengawas",
         16, True, NAVY)
    isi2 = []
    if p["catatan"]:
        isi2.append("• " + p["catatan"])
    if p["deviasi"] < -0.0005 and not p["selesai"]:
        isi2.append(f"• Deviasi {tanda(p['deviasi'])}%: penyedia jasa diinstruksikan menambah tenaga kerja (tukang "
                    "& pekerja) dan mengatur ulang waktu kerja (lembur / shift)"
                    + (" serta menyusun rencana percepatan." if p["deviasi"] < -5 else "."))
    for k in kendala or []:
        isi2.append("• Kendala: " + k)
    teks(s, x2 + Inches(0.2), Inches(1.95), kol - Inches(0.4), Inches(4.7), isi2 or ["• -"], 14)


def slide_foto(deck, nama, p):
    s = deck.slide(f"Dokumentasi Lapangan — {nama}", f"{p['jenis']} ke-{p['rom']} • {p['periode']}")
    foto = p["foto"][:4]
    if not foto:
        kotak_isi(s, MARGIN, Inches(1.35), deck.W - 2 * MARGIN, Inches(5.4), ABU_MUDA)
        teks(s, MARGIN, Inches(3.5), deck.W - 2 * MARGIN, Inches(1),
             [f"Foto dokumentasi {p['jenis'].lower()} ke-{p['rom']} belum tersedia.",
              "Taruh foto di DATA FISIK/<paket>/dokumentasi/minggu_<nomor>/ (maks. 4 foto per minggu)."],
             14, False, ABU, PP_ALIGN.CENTER)
        return
    gx, gy = Inches(0.2), Inches(0.2)
    area_w, area_h = deck.W - 2 * MARGIN, Inches(5.45)
    kol = 2 if len(foto) > 1 else 1
    brs = 2 if len(foto) > 2 else 1
    cw, chh = (area_w - gx * (kol - 1)) / kol, (area_h - gy * (brs - 1)) / brs
    for i, f in enumerate(foto):
        r, c = divmod(i, kol)
        x, y = MARGIN + c * (cw + gx), Inches(1.3) + r * (chh + gy)
        kotak_isi(s, int(x), int(y), int(cw), int(chh), RGBColor(0x1A, 0x1A, 0x1A))
        gambar_muat(s, f, int(x), int(y), int(cw), int(chh))


def slide_penutup(deck, data, kendala, narasi, sumber):
    s = deck.slide("Kesimpulan & Tindak Lanjut")
    teks(s, MARGIN, Inches(1.35), deck.W - 2 * MARGIN, Inches(2.4), narasi, 16)
    if sumber == "ai":
        teks(s, deck.W - MARGIN - Inches(4.2), Inches(1.1), Inches(4), Inches(0.25),
             "narasi disusun AI lokal — periksa sebelum dipresentasikan", 9, False, ABU, PP_ALIGN.RIGHT, miring=True)
    tindak = []
    for nama, pk, p in data:
        if p["selesai"]:
            tindak.append(f"{nama}: pekerjaan selesai 100% — lanjutkan pemeriksaan hasil pekerjaan / serah terima.")
        elif p["deviasi"] < -5:
            tindak.append(f"{nama}: terlambat {angka(-p['deviasi'])}% — instruksikan penambahan tenaga kerja, "
                          "lembur / shift, dan rencana percepatan dari penyedia jasa.")
        elif p["deviasi"] < -0.0005:
            tindak.append(f"{nama}: di bawah rencana {angka(-p['deviasi'])}% — tambah tenaga kerja & atur waktu kerja "
                          "(lembur / shift), pantau material.")
        else:
            tindak.append(f"{nama}: progres sesuai/lebih cepat dari rencana — pertahankan, jaga mutu dan K3.")
    for k in kendala or []:
        tindak.append("Kendala: " + k)
    kotak_isi(s, MARGIN, Inches(3.9), deck.W - 2 * MARGIN, Inches(2.85), ABU_MUDA)
    teks(s, MARGIN + Inches(0.2), Inches(4.0), Inches(5), Inches(0.4), "Tindak lanjut", 16, True, NAVY)
    teks(s, MARGIN + Inches(0.2), Inches(4.45), deck.W - 2 * MARGIN - Inches(0.4), Inches(2.25),
         ["• " + t for t in tindak], 14)


# ----------------------------------------------------------------- utama
def muat_proyek(folder, template=None, data_app=None, files=None):
    proyek, base_fisik = (os.path.dirname(os.path.abspath(files[0])), None) if files else bl.lokasi_data(folder)
    bl.muat_rujukan(data_app)
    tpl_dir, src_root = bl.folder_template_src(proyek, template, data_app)
    paket = (bl.paket_dari_file(files, src_root, data_app) if files else
             bl.cari_paket(proyek, "LAPORAN FISIK.xlsx", src_root, base_fisik))
    for pk in paket:
        if not os.path.exists(pk["data"]):
            sys.exit(f"TIDAK DITEMUKAN: {pk['data']}")
    kpath = bl.cari_file_data("konfigurasi_laporan.json", proyek, data_app)
    cfg = dict(bl.KONFIG_DEFAULT)
    if kpath:
        with open(kpath, encoding="utf-8") as f:
            cfg.update(json.load(f))
    fpath = bl.cari_file_data(bl.FORM_KONTRAK, proyek, data_app)
    if fpath:
        cfg = bl.terapkan_form(cfg, bl.baca_form_kontrak(fpath))
    for pk in paket:
        pk["d"] = bl.hitung(bl.baca_laporan_fisik(pk["data"]), cfg)
        if not pk["label"]:
            pk["label"] = ""
    return proyek, tpl_dir, src_root, paket, cfg


def bulan_tersedia(d):
    return [b for b, _, _, _ in bl.minggu_per_bulan(d, len(d["real"]))]


def main():
    ap = argparse.ArgumentParser(description="Presentasi laporan pengawasan mingguan/bulanan (PowerPoint)")
    ap.add_argument("proyek", nargs="?", default="",
                    help="Folder laporan fisik (DATA FISIK) atau folder proyek yang berisinya (atau pakai --file)")
    ap.add_argument("--file", action="append", default=[], help="file laporan fisik .xlsx (boleh diulang)")
    g = ap.add_mutually_exclusive_group()
    g.add_argument("--mingguan", metavar="N", help="minggu: 7, 5-7, 1,3,5, terakhir, semua (1 file PPT per minggu)")
    g.add_argument("--bulanan", metavar="N", help="bulan: 2, 1-3, terakhir, semua (1 file PPT per bulan)")
    g.add_argument("--daftar", action="store_true", help="tampilkan minggu & bulan yang tersedia")
    ap.add_argument("--paket", action="append", default=[],
                    help="hanya paket ini (boleh diulang / sebagian nama). Default: semua paket")
    ap.add_argument("--ai", default="tanpa", choices=["tanpa", "ollama", "lmstudio"],
                    help="AI lokal untuk menulis narasi (default: tanpa, pakai kalimat baku)")
    ap.add_argument("--model", default="qwen3:4b-instruct", help="nama model AI lokal (default: qwen3:4b-instruct)")
    ap.add_argument("--url-ai", default="", help="alamat server AI (default sesuai --ai)")
    ap.add_argument("--output", default="", help="folder hasil (default: <proyek>/LAPORAN PENGAWASAN/PRESENTASI)")
    ap.add_argument("--template", default="", help="folder template lain (default: <proyek>/template, lalu bawaan skill)")
    ap.add_argument("--data-app", default="", help="folder berisi data kontrak, konfigurasi dan src/ (logo) dari GUI")
    a = ap.parse_args()

    proyek, tpl_dir, src_root, paket, cfg = muat_proyek(
        a.proyek, os.path.abspath(a.template) if a.template else None,
        os.path.abspath(a.data_app) if a.data_app else None, a.file)
    paket = bl.saring_paket(paket, a.paket)

    if a.daftar or not (a.mingguan or a.bulanan):
        for pk in paket:
            d = pk["d"]
            print(f"{pk['label'] or 'Paket'}: minggu realisasi I–{ROMAWI[len(d['real'])]} "
                  f"(1–{len(d['real'])}), bulan " + ", ".join(str(b) for b in bulan_tersedia(d)) +
                  f"; progres terakhir {angka(d['real'][-1]['total'])}%")
        if not a.daftar:
            print("\nPilih salah satu: --mingguan N  atau  --bulanan N  (N boleh 5-7, terakhir, semua)")
        return

    mingguan = bool(a.mingguan)
    spec = (a.mingguan or a.bulanan).strip().lower()
    if mingguan:
        terakhir = max(len(pk["d"]["real"]) for pk in paket)
        batas = max(len(pk["d"]["minggu"]) for pk in paket)
    else:
        terakhir = max(max(bulan_tersedia(pk["d"]) or [1]) for pk in paket)
        batas = max(len(pk["d"]["bulan"]) for pk in paket)
    if spec in ("terakhir", "last", "akhir"):
        daftar_no = [terakhir]
    elif spec in ("semua", "all", "*"):
        daftar_no = list(range(1, terakhir + 1))
    else:
        daftar_no = bl.pilih_periode(spec, range(1, batas + 1))
    if not daftar_no:
        sys.exit(f"{'Minggu' if mingguan else 'Bulan'} '{spec}' di luar jadwal (maks. {batas}).")

    ai = AI(a.ai, a.model, a.url_ai)
    out_dir = a.output or os.path.join(proyek, "LAPORAN PENGAWASAN", "PRESENTASI")
    os.makedirs(out_dir, exist_ok=True)
    gagal = False
    for no in daftar_no:
        gagal |= not buat_satu(a, no, mingguan, paket, cfg, tpl_dir, src_root, ai, out_dir)
    if gagal:
        sys.exit(1)


def buat_satu(a, no, mingguan, paket, cfg, tpl_dir, src_root, ai, out_dir):
    """Satu file PPT untuk satu minggu/bulan. Kembalikan True bila tersimpan."""
    iu = cfg.get("informasi_umum") or {}
    konsultan = iu.get("konsultan") or paket[0]["d"].get("konsultan", "")
    logo_k = bl.cari_gambar_di([src_root], "logo_perusahaan")
    logo_o = bl.cari_gambar_di([src_root], "logo_opd")
    tpl_ppt = next((os.path.join(tpl_dir, n) for n in ("TEMPLATE PRESENTASI.pptx",)
                    if os.path.exists(os.path.join(tpl_dir, n))), None)
    deck = Deck(tpl_ppt, f"Konsultan Pengawas: {konsultan}", logo_k)

    data = []
    for pk in paket:
        nama = pk["label"].title() if pk["label"] else "Paket Pekerjaan"
        p = info_mingguan(pk["d"], cfg, no, pk["src"]) if mingguan else info_bulanan(pk["d"], cfg, no, pk["src"])
        data.append((nama, pk, p))
    jenis = "Mingguan" if mingguan else "Bulanan"
    print(f"Membuat presentasi {jenis} ke-{ROMAWI[no]} untuk {len(data)} paket"
          + (f" (narasi: {a.ai} {a.model})" if ai.aktif else " (narasi: kalimat baku)") + " ...")

    slide_cover(deck, cfg, jenis, data[0][2], [pk for _, pk, _ in data], logo_k, logo_o)
    if len(data) > 1:
        slide_ringkasan(deck, data, data[0][2])
    kendala = cfg.get("kendala") or []
    peringatan = []
    for nama, pk, p in data:
        d = pk["d"]
        print(f"  - {nama}: rencana {angka(p['rencana'])}%, realisasi {angka(p['realisasi'])}%, "
              f"deviasi {tanda(p['deviasi'])}%")
        fakta = fakta_paket(nama, d, p)
        baku = narasi_baku(nama, d, p)
        angka_boleh = [angka(p[x]) for x in ("rencana", "realisasi", "progres_periode")] + [
            tanda(p["deviasi"]), angka(abs(p["deviasi"])), "100", str(d["waktu"]),
            str(p["no"]), str(d["idx_selesai"] + 1)]  # nomor minggu/bulan boleh ditulis 7 maupun VII
        narasi, sumber = ai.narasi(
            fakta, baku, angka_boleh,
            f"Tulis paragraf uraian progres {p['jenis'].lower()} ke-{p['rom']} untuk slide presentasi kepada "
            f"Pemberi Tugas." + (" Deviasi negatif: tutup dengan arahan pengawas agar penyedia jasa menambah tenaga "
                                 "kerja dan mengatur ulang waktu kerja (manajemen waktu & pekerja)."
                                 if p["deviasi"] < -0.0005 and not p["selesai"] else ""))
        slide_info(deck, nama, d, cfg, pk["src"])
        slide_progres(deck, nama, d, p, narasi, sumber)
        slide_kurva(deck, nama, d, p)
        if p.get("kelompok"):
            slide_kelompok(deck, nama, p)
        slide_kegiatan(deck, nama, d, p, kendala)
        slide_foto(deck, nama, p)
        if not p["foto"] and not p["sudah_selesai_sebelumnya"]:
            peringatan.append(f"{nama}: foto dokumentasi {p['jenis'].lower()} ke-{p['rom']} belum ada.")

    fakta_all = []
    for nama, pk, p in data:
        fakta_all += [f"{nama}: rencana {angka(p['rencana'])}%, realisasi {angka(p['realisasi'])}%, "
                      f"deviasi {tanda(p['deviasi'])}%, {status_dev(p['deviasi'], p['selesai']).lower()}"]
    fakta_all += ["Kendala: " + k for k in kendala]
    baku = " ".join(narasi_baku(n, pk["d"], p).split(". ")[0] + "." for n, pk, p in data)
    angka_boleh = []
    for _, pk, p in data:
        angka_boleh += [angka(p["rencana"]), angka(p["realisasi"]), tanda(p["deviasi"]), angka(abs(p["deviasi"]))]
    kes, sumber = ai.narasi(fakta_all, baku, angka_boleh + ["100", str(no)],
                            f"Tulis kesimpulan laporan pengawasan {jenis.lower()} ke-{ROMAWI[no]} untuk semua paket."
                            + (" Untuk paket berdeviasi negatif, sertakan arahan menambah tenaga kerja dan mengatur "
                               "waktu kerja." if any(p["deviasi"] < -0.0005 and not p["selesai"]
                                                     for _, _, p in data) else ""),
                            maks_kalimat=5)
    slide_penutup(deck, data, kendala, kes, sumber)

    nama_f = bl.nama_hasil(f"Presentasi {jenis.title()} {ROMAWI[no]}", out_dir, "")
    if a.paket and len(data) == 1:
        nama_f += f" {data[0][0]}"
    keluar = os.path.join(out_dir, nama_f + ".pptx")
    try:
        deck.simpan(keluar)
    except PermissionError:
        print(f"GAGAL menyimpan (file sedang dibuka di PowerPoint?): {keluar}")
        return False
    print(f"Selesai: {keluar}  ({deck.n} slide)")
    for c in ai.catatan + peringatan:
        print("  * " + c)
    ai.catatan.clear()
    return True


if __name__ == "__main__":
    main()
