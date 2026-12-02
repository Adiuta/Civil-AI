#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Membuat folder "LAPORAN PENGAWASAN" berisi semua dokumen dari folder template,
diisi otomatis dari LAPORAN FISIK.xlsx dan gambar di folder src/.

Pemakaian:
    python buat_laporan.py "<folder proyek>" [--pdf] [--output "LAPORAN PENGAWASAN"]

Butuh: Windows + Microsoft Excel & Word, Python dengan openpyxl, python-docx, pywin32.
"""
import argparse
import copy
import datetime as dt
import glob
import json
import os
import re
import shutil
import sys
import tempfile
import time

import openpyxl
import docx
try:
    import win32com.client as win32  # hanya dibutuhkan untuk membuat Excel/Word/PDF (Windows)
except ImportError:  # modul baca data tetap bisa dipakai (mis. oleh buat_ppt.py) tanpa pywin32
    win32 = None

ROMAWI = ["", "I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII",
          "XIII", "XIV", "XV", "XVI", "XVII", "XVIII", "XIX", "XX"]
BULAN = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus",
         "September", "Oktober", "November", "Desember"]
RE_ROMAWI = re.compile(r"^(X{0,3})(IX|IV|V?I{0,3})$")
IMG_EXT = (".png", ".jpg", ".jpeg", ".bmp", ".gif")

# Teks yang tertulis di template saat ini (akan diganti dengan data proyek).
# Jika template diganti dengan proyek lain, cukup sesuaikan nilai di sini.
# Penanda di template Word (dicari lalu diganti data kontrak). Template TIDAK berisi data kontrak nyata (nama paket,
# dinas, kontraktor, konsultan, nomor/nilai SPK, nama orang): semuanya penanda [[...]].
TPL = {
    "pekerjaan": "[[PEKERJAAN]]",
    "pekerjaan_tanpa_belanja": "[[PEKERJAAN TANPA BELANJA]]",
    "pekerjaan_pengawasan": "[[PEKERJAAN PENGAWASAN]]",
    "opd": "[[PEMBERI TUGAS]]",
    "nospk": "[[NO SPK]]",
    "tglspk": "[[TANGGAL SPK]]",
    "nilai": "[[NILAI SPK]]",
    "kontraktor": "[[KONTRAKTOR]]",
    "konsultan": "[[KONSULTAN]]",
    "konsultan_kapital": "[[KONSULTAN KAPITAL]]",
    "kecamatan": "[[LOKASI]]",
    "tempat_tgl": "[[KOTA, BULAN TAHUN]]",
    "bulan_mobilisasi": "bulan September 2026",
    "nama_direktur": "Nama Direktur",
    "ttd": ["Tanda Tanan Direktur", "Tanda Tangan Direktur"],
    "minggu_selesai": "Minggu ke-IX",
    "periode_selesai": "27 Juli s/d 02 Agustus 2026",
    "durasi": "90 hari kalender (14 Minggu)",
    "deviasi": "+38,871%",
    "kendala": "Kurangnya tenaga kerja pada awal minggu.",
    "tahun": "2026",
}

KONFIG_DEFAULT = {
    "_petunjuk": "Isi data yang tidak ada di LAPORAN FISIK.xlsx. Kosongkan jika tidak tahu.",
    "kota": "",
    "informasi_umum": {"pemberi_tugas": "", "pekerjaan": "", "lokasi": "", "tahun": "", "konsultan": ""},
    "spk_konsultan": {"nomor": "", "tanggal": "", "nilai": ""},
    "no_spmk": "",
    "tanggal_laporan": "",
    "kendala": ["Kurangnya tenaga kerja pada awal minggu."],
    "catatan_mingguan": {
        "default": "Menghimbau kepada seluruh pekerja untuk selalu menggunakan APD lengkap "
                   "(helm, rompi, sepatu safety) sesuai standar SMKK."
    },
    "pekerjaan_diawasi": {},
    "ganti_kop_cover": True,
}


# ----------------------------------------------------------------- util
# subfolder hasil bawaan: nama file memakai nama folder proyek di atasnya
FOLDER_UMUM = {"LAPORAN FISIK", "LAPORAN PENGAWASAN", "HASIL", "OUTPUT", "LAPORAN MINGGUAN DAN BULANAN", "PRESENTASI"}


def nama_folder(folder):
    """Nama folder proyek untuk nama file hasil (subfolder bawaan seperti 'LAPORAN PENGAWASAN' dilewati)."""
    folder = os.path.normpath(os.path.abspath(folder or "."))
    while os.path.basename(folder).upper() in FOLDER_UMUM and os.path.dirname(folder) != folder:
        folder = os.path.dirname(folder)
    nm = re.sub(r'[\\/:*?"<>|]+', " ", os.path.basename(folder)).strip()
    return nm or "PROYEK"


def nama_hasil(jenis, folder, ext=".xlsx"):
    """Nama file hasil seragam: '<jenis> <nama folder>', mis. 'MC0 SDN 2 Sangkan Gunung.xlsx'."""
    return f"{jenis} {nama_folder(folder)}{ext}"


def log(msg):
    print(msg, flush=True)


def is_romawi(v):
    return isinstance(v, str) and v.strip() != "" and bool(RE_ROMAWI.match(v.strip()))


def is_kelompok(v):
    """Nomor kelompok pekerjaan: Romawi (I, II, ...) atau huruf besar tunggal (A, B, ...)."""
    return is_romawi(v) or (isinstance(v, str) and bool(re.fullmatch(r"[A-Z]", v.strip())))


def is_subkelompok(v):
    """Nomor sub-kelompok: I.1, II.3, A.1, B.2, ..."""
    return isinstance(v, str) and bool(re.fullmatch(r"(?:[IVX]+|[A-Z])\.\d+", v.strip()))


def tgl_id(d):
    return f"{d.day:02d} {BULAN[d.month - 1]} {d.year}"


def rupiah(x):
    s = f"{x:,.2f}".replace(",", "#").replace(".", ",").replace("#", ".")
    return "Rp" + s


def pct(x, dec=3):
    s = f"{x:,.{dec}f}".replace(",", "#").replace(".", ",").replace("#", ".")
    return s


def serial(d):
    return (d - dt.datetime(1899, 12, 30)).days


def parse_tgl(v):
    if isinstance(v, dt.datetime):
        return v
    if isinstance(v, dt.date):
        return dt.datetime(v.year, v.month, v.day)
    if isinstance(v, str) and v.strip():
        for f in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y"):
            try:
                return dt.datetime.strptime(v.strip(), f)
            except ValueError:
                pass
        # "05 Juni 2026" / "5 Agustus 2026" / "05 Agu 2026"
        m = re.match(r"^\s*(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})\s*$", v)
        if m:
            nama = m.group(2).lower()
            for i, b in enumerate(BULAN):
                if b.lower().startswith(nama[:3]):
                    return dt.datetime(int(m.group(3)), i + 1, int(m.group(1)))
    return None


# Form teks data kontrak pengawasan (label di kiri ":" -> kunci konfigurasi)
FORM_KONTRAK = "DATA KONTRAK PENGAWASAN.txt"
FORM_LABEL = {
    "PEMBERI TUGAS": ("informasi_umum", "pemberi_tugas"),
    "PEKERJAAN": ("informasi_umum", "pekerjaan"),
    "LOKASI": ("informasi_umum", "lokasi"),
    "TAHUN ANGGARAN": ("informasi_umum", "tahun"),
    "KONSULTAN PENGAWAS": ("informasi_umum", "konsultan"),
    "NO. SPK": ("spk_konsultan", "nomor"),
    "TANGGAL SPK": ("spk_konsultan", "tanggal"),
    "NILAI SPK": ("spk_konsultan", "nilai"),
    "NILAI KONTRAK": ("spk_konsultan", "nilai"),
    "NO. SPMK": (None, "no_spmk"),
    "KOTA": (None, "kota"),
}


def baca_kontrak_dokumen(path):
    """Data kontrak dari dokumen pengguna: Word (.docx: paragraf / tabel 'Label : isi'), Excel (.xlsx: sel
    'Label' | ':' | 'isi' atau 'Label : isi'), atau teks .txt. Label No. / Tanggal SPK / Nilai yang muncul SESUDAH
    'Kontraktor Penyedia' = data kontraktor fisik (dikembalikan dengan akhiran ' KONTRAKTOR'; data kontraktor di
    laporan diambil dari laporan fisik, jadi yang dipakai app hanya data pengawasan). -> {LABEL: isi}"""
    pasang = []
    ext = os.path.splitext(path)[1].lower()
    if ext == ".docx":
        import docx
        doc = docx.Document(path)
        for p in doc.paragraphs:
            pasang.append(p.text)
        for t in doc.tables:
            for row in t.rows:
                sel = []
                for c in row.cells:
                    x = " ".join(c.text.split())
                    if not sel or sel[-1] != x:
                        sel.append(x)
                pasang.append(" : ".join(x for x in sel if x and x != ":"))
    elif ext in (".xlsx", ".xlsm"):
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        for ws in wb.worksheets:
            for row in ws.iter_rows(max_col=12, values_only=True):
                sel = [" ".join(str(v).split()) for v in row if v not in (None, "") and str(v).strip() != ":"]
                if sel:
                    pasang.append(" : ".join(sel) if len(sel) > 1 and ":" not in sel[0] else " ".join(sel))
        wb.close()
    else:
        with open(path, encoding="utf-8-sig", errors="replace") as f:
            pasang = f.read().splitlines()
    peta = {"PEMBERI TUGAS": "PEMBERI TUGAS", "PEKERJAAN": "PEKERJAAN", "NAMA PEKERJAAN": "PEKERJAAN",
            "LOKASI": "LOKASI", "TAHUN ANGGARAN": "TAHUN ANGGARAN", "TAHUN": "TAHUN ANGGARAN",
            "KONSULTAN PENGAWAS": "KONSULTAN PENGAWAS", "KONSULTAN": "KONSULTAN PENGAWAS", "NO. SPMK": "NO. SPMK",
            "KONTRAKTOR PENYEDIA": "KONTRAKTOR PENYEDIA", "KONTRAKTOR": "KONTRAKTOR PENYEDIA",
            "PENYEDIA": "KONTRAKTOR PENYEDIA", "PENYEDIA JASA": "KONTRAKTOR PENYEDIA",
            "WAKTU PELAKSANAAN": "WAKTU PELAKSANAAN"}
    hasil, kontraktor, kunci, lanjut = {}, False, None, False
    for baris in pasang:
        m = re.match(r"^\s*([A-Za-z][A-Za-z .()/]*?)\s*:\s*(.*)$", baris or "")
        if not m:
            # baris lanjutan isian sebelumnya (mis. nama instansi 2 baris); baris kosong memutus
            if lanjut and kunci in hasil and (baris or "").strip():
                hasil[kunci] = hasil[kunci] + " " + " ".join(baris.split())
            else:
                lanjut = False
            continue
        lab = re.sub(r"\s+", " ", m.group(1)).strip().upper().rstrip(".")
        lab = re.sub(r"\s*\(.*\)$", "", lab).strip()
        isi = " ".join(m.group(2).split())
        if lab in peta:
            kunci = peta[lab]
            if kunci == "KONTRAKTOR PENYEDIA":
                kontraktor = True
        elif re.fullmatch(r"(NO|NOMOR)\.? ?SPK|NO\.? ?KONTRAK|NOMOR KONTRAK", lab):
            kunci = "NO. SPK KONTRAKTOR" if kontraktor else "NO. SPK"
        elif re.fullmatch(r"(TANGGAL|TGL)\.? ?(SPK|KONTRAK)", lab):
            kunci = "TANGGAL SPK KONTRAKTOR" if kontraktor else "TANGGAL SPK"
        elif re.fullmatch(r"NILAI ?(SPK|KONTRAK)", lab):
            kunci = "NILAI KONTRAK KONTRAKTOR" if kontraktor else "NILAI SPK"
        else:
            kunci = None
            continue
        lanjut = False
        if isi and kunci not in hasil:
            hasil[kunci] = isi
            lanjut = True
    return hasil


def baca_form_kontrak(path):
    """Baca form .txt 'Label : isi'. Baris lanjutan (diawali spasi) disambung ke isian sebelumnya."""
    hasil, kunci = {}, None
    with open(path, encoding="utf-8-sig", errors="replace") as f:
        for baris in f:
            if baris.lstrip().startswith("#") or baris.startswith("==="):
                kunci = None
                continue
            m = re.match(r"^([A-Za-z][A-Za-z .]*?)\s*:(.*)$", baris.rstrip("\r\n"))
            if m and m.group(1).strip().upper() in FORM_LABEL:
                kunci = m.group(1).strip().upper()
                hasil[kunci] = m.group(2).strip()
            elif kunci and baris[:1] in (" ", "\t") and baris.strip():
                hasil[kunci] = (hasil[kunci] + " " + baris.strip()).strip()
            elif not baris.strip():
                kunci = None
    return hasil


def terapkan_form(cfg, isian):
    """Isian form menimpa nilai di konfigurasi (hanya yang terisi)."""
    for label, nilai in isian.items():
        grup, k = FORM_LABEL[label]
        if grup:
            cfg.setdefault(grup, {})
            cfg[grup] = dict(cfg[grup])
            cfg[grup][k] = nilai
        else:
            cfg[k] = nilai
    tgl = cfg.get("spk_konsultan", {}).get("tanggal")
    if tgl and parse_tgl(tgl) is None:
        raise SystemExit(f"Tanggal SPK di form tidak dikenali: '{tgl}'. Tulis seperti: 05 Juni 2026")
    return cfg


def txt(v):
    return "" if v is None else str(v).strip()


# ----------------------------------------------------------------- baca LAPORAN FISIK
def baca_database(ws):
    d = {"kontraktor_tim": {}, "konsultan_tim": {}}
    seksi = None
    for r in range(1, ws.max_row + 1):
        b, c = txt(ws.cell(r, 2).value), ws.cell(r, 3).value
        bu = b.upper()
        if bu.startswith("PENYEDIA"):
            seksi = "kontraktor_tim"; d["kontraktor"] = txt(c); continue
        if bu.startswith("KONSULTAN"):
            seksi = "konsultan_tim"; d["konsultan"] = txt(c); continue
        if bu.startswith("KEPALA DINAS"):
            seksi = None
            baris = [b]
            rr = r + 1
            while txt(ws.cell(rr, 2).value):
                baris.append(txt(ws.cell(rr, 2).value)); rr += 1
            opd = " ".join(baris)
            opd = re.sub(r"^Kepala\s+", "", opd)
            opd = opd.replace("Menengah Perindustrian", "Menengah, Perindustrian")
            d["opd"] = re.sub(r"\s+", " ", opd).strip()
            continue
        if seksi and b and bu not in ("MINNGU", "MINGGU", "BULAN"):
            if bu in ("DIREKTUR", "PELAKSANA", "K3", "TEAM LEADER", "INSPECTOR"):
                d[seksi][bu] = txt(c)
                continue
            seksi = None
        keymap = {"KEGIATAN": "kegiatan", "SUB KEGIATAN": "subkegiatan", "PEKERJAAN": "pekerjaan",
                  "LOKASI": "lokasi", "NO. SPK": "nospk", "TANGGAL SPK": "tglspk", "NILAI SPK": "nilai",
                  "NO. SPMK": "nospmk", "TANGGAL SPMK": "tglspmk", "WAKTU PELAKSANAAN": "waktu",
                  "TAHUN ANGGARAN": "tahun", "PPK": "ppk", "PPTK": "pptk"}
        if bu in keymap and keymap[bu] not in d:
            d[keymap[bu]] = c
    # jadwal mingguan & bulanan
    minggu, bulan, mode = [], [], None
    for r in range(1, ws.max_row + 1):
        b = txt(ws.cell(r, 2).value)
        if b.upper() in ("MINNGU", "MINGGU"):
            mode = minggu; continue
        if b.upper() == "BULAN":
            mode = bulan; continue
        if mode is not None and is_romawi(b):
            m, s = parse_tgl(ws.cell(r, 4).value), parse_tgl(ws.cell(r, 5).value)
            if m and s:
                mode.append({"rom": b, "nama": txt(ws.cell(r, 3).value), "mulai": m, "sampai": s})
        elif mode is not None and b == "" and ws.cell(r, 4).value is None:
            pass
    d["minggu"], d["bulan"] = minggu, bulan
    d["pekerjaan"] = txt(d.get("pekerjaan"))
    d["tglspk"] = parse_tgl(d.get("tglspk"))
    d["waktu"] = int(d.get("waktu") or 0)
    d["tahun"] = txt(d.get("tahun")) or str(d["tglspk"].year)
    d["nilai"] = float(d.get("nilai") or 0)
    return d


def nama_item(c, dd, parent):
    rapi = lambda s: re.sub(r"\s+", " ", s).strip()
    c, dd = rapi(txt(c)), rapi(txt(dd))
    if c == "-" or (not c and dd):
        nm = re.sub(r"^Pek\.\s*", "", dd).strip()
        return f"{rapi(parent)} - {nm}" if parent else nm
    return c


def baca_rab(ws):
    """Kembalikan list baris: dict(jenis=group|sub|item, no, nama, jumlah)."""
    rows, parent, real_cost = [], None, None
    mulai = False
    for r in range(1, ws.max_row + 1):
        b, c, d_, j = ws.cell(r, 2).value, ws.cell(r, 3).value, ws.cell(r, 4).value, ws.cell(r, 10).value
        f = txt(ws.cell(r, 6).value).upper()
        if f.startswith("REAL COST"):
            real_cost = float(j); break
        bs = txt(b)
        if not mulai:
            if is_kelompok(bs) and txt(c):
                mulai = True
            else:
                continue
        if is_kelompok(bs) and txt(c):
            rows.append({"jenis": "group", "no": bs, "nama": txt(c)}); parent = None
        elif is_subkelompok(bs):
            rows.append({"jenis": "sub", "no": bs, "nama": txt(c)}); parent = None
        elif isinstance(j, (int, float)) and j and (txt(c) or txt(d_)) and f != "JUMLAH":
            nm = nama_item(c, d_, parent)
            rows.append({"jenis": "item", "no": bs if bs and txt(c) != "-" else "-",
                         "nama": nm, "jumlah": float(j), "anak": txt(c) == "-"})
        elif bs and txt(c) and j is None:
            parent = txt(c)  # judul induk (mis. "Pek. Kolom K1 (15/15)")
    if not real_cost:
        real_cost = sum(x["jumlah"] for x in rows if x["jenis"] == "item")
    for x in rows:
        if x["jenis"] == "item":
            x["bobot"] = x["jumlah"] / real_cost * 100
    # bobot group & sub
    cur_g = cur_s = None
    for x in rows:
        if x["jenis"] == "group":
            cur_g, cur_s = x, None; x["bobot"] = 0.0
        elif x["jenis"] == "sub":
            cur_s = x; x["bobot"] = 0.0
        else:
            cur_g["bobot"] += x["bobot"]
            if cur_s:
                cur_s["bobot"] += x["bobot"]
    return rows, real_cost


def baca_ts(ws):
    """Rencana bobot per minggu per kelompok (group romawi) dari sheet TS."""
    hdr_row, col0 = None, None
    for r in range(1, 80):
        for c in range(1, 40):
            if ws.cell(r, c).value == 1 and ws.cell(r, c + 1).value == 2:
                hdr_row, col0 = r, c; break
        if hdr_row:
            break
    cols = []
    c = col0
    while isinstance(ws.cell(hdr_row, c).value, (int, float)):
        cols.append(c); c += 1
    groups, cur = [], None
    for r in range(hdr_row + 1, ws.max_row + 1):
        b, cc = txt(ws.cell(r, 2).value), txt(ws.cell(r, 3).value)
        if txt(ws.cell(r, 5).value).upper() == "JUMLAH" or txt(ws.cell(r, 2).value).upper() == "RENCANA":
            break
        if is_kelompok(b) and cc:
            cur = {"no": b, "nama": cc, "minggu": [0.0] * len(cols)}; groups.append(cur); continue
        if cur is None:
            continue
        for i, col in enumerate(cols):
            v = ws.cell(r, col).value
            if isinstance(v, (int, float)):
                cur["minggu"][i] += float(v)
    return groups


def baca_item_jadwal(ws):
    """Daftar item + bobot dari sheet jadwal (TS / SC / SC add) untuk tabel Laporan Akhir.
    Kolom bobot = kolom berjudul 'BOBOT'; bila ada sub-kolom 'ADD. I/II' dipakai yang paling kanan
    (bobot setelah addendum). Item dengan bobot '-' / kosong (dihapus di addendum) dilewati."""
    hdr = col_b = None
    for r in range(1, 80):
        for c in range(1, 30):
            if txt(ws.cell(r, c).value).upper() == "BOBOT":
                hdr, col_b = r, c; break
        if hdr:
            break
    if not hdr:
        return []
    for r in (hdr + 1, hdr + 2):
        for c in range(col_b, col_b + 4):
            if txt(ws.cell(r, c).value).upper().startswith("ADD"):
                col_b = max(col_b, c)
    rows, parent = [], None
    for r in range(hdr + 1, ws.max_row + 1):
        if txt(ws.cell(r, 5).value).upper() == "JUMLAH" or txt(ws.cell(r, 2).value).upper() == "RENCANA":
            break
        b, c, d_ = txt(ws.cell(r, 2).value), ws.cell(r, 3).value, ws.cell(r, 4).value
        bobot = ws.cell(r, col_b).value
        if is_kelompok(b) and txt(c):
            rows.append({"jenis": "group", "no": b, "nama": re.sub(r"\s+", " ", txt(c))}); parent = None
        elif is_subkelompok(b):
            rows.append({"jenis": "sub", "no": b, "nama": re.sub(r"\s+", " ", txt(c))}); parent = None
        elif isinstance(bobot, (int, float)) and bobot > 0 and (txt(c) or txt(d_)):
            rows.append({"jenis": "item", "no": b if b and txt(c) != "-" else "-",
                         "nama": nama_item(c, d_, parent), "bobot": float(bobot), "anak": txt(c) == "-"})
        elif b and txt(c) and txt(c) != "-" and not (isinstance(bobot, (int, float)) and bobot > 0):
            parent = txt(c)  # judul induk (mis. "Pek. Kolom K1 (15/15)") atau item yang dihapus
    cur_g = cur_s = None
    for x in rows:
        if x["jenis"] == "group":
            cur_g, cur_s = x, None; x["bobot"] = 0.0
        elif x["jenis"] == "sub":
            cur_s = x; x["bobot"] = 0.0
        elif cur_g is not None:
            cur_g["bobot"] += x["bobot"]
            if cur_s is not None:
                cur_s["bobot"] += x["bobot"]
    # buang sub-kelompok yang tidak punya item
    return [x for x in rows if not (x["jenis"] == "sub" and x["bobot"] == 0)]


def baca_mingguan(ws):
    """Progres realisasi per kelompok per minggu + item yang dikerjakan tiap minggu."""
    blok = []  # kolom label "MINGGU X"
    no_minggu = []  # nomor minggu dari label (I -> 1, VII -> 7, ...)
    hdr = None
    for r in range(1, 15):
        for c in range(1, ws.max_column + 1):
            v = txt(ws.cell(r, c).value).upper()
            if v.startswith("MINGGU ") and is_romawi(v.split(" ", 1)[1].strip()):
                blok.append(c); hdr = r
                no_minggu.append(ROMAWI.index(v.split(" ", 1)[1].strip()))
        if blok:
            break
    if not blok:
        return {}
    hasil = [{"group": {}, "dikerjakan": []} for _ in blok]
    cur_g, parent = None, None
    jumlah_row = None
    for r in range(hdr + 1, ws.max_row + 1):
        if txt(ws.cell(r, 8).value).upper() == "JUMLAH":
            jumlah_row = r; break
        b, c, d_ = txt(ws.cell(r, 2).value), ws.cell(r, 3).value, ws.cell(r, 4).value
        bobot = ws.cell(r, 10).value
        if is_kelompok(b) and txt(c):
            cur_g = b; parent = None; continue
        if is_subkelompok(b):
            parent = None; continue
        if not isinstance(bobot, (int, float)) or not bobot:
            if txt(c) and txt(c) not in ("0", "-"):
                parent = txt(c)
            continue
        nm = nama_item(c, d_, parent)
        for i, col in enumerate(blok):
            thd = ws.cell(r, col + 2).value
            ini = ws.cell(r, col - 1).value
            if isinstance(thd, (int, float)) and cur_g:
                hasil[i]["group"][cur_g] = hasil[i]["group"].get(cur_g, 0.0) + float(thd)
            if isinstance(ini, (int, float)) and ini > 0:
                hasil[i]["dikerjakan"].append(nm)
    keluar = {}
    for i, col in enumerate(blok):
        v = ws.cell(jumlah_row, col + 2).value if jumlah_row else None
        if isinstance(v, (int, float)):
            hasil[i]["total"] = float(v)
            keluar[no_minggu[i]] = hasil[i]
    return keluar  # {nomor minggu: data}


def baca_laporan_fisik(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    sh = {s.strip().upper(): wb[s] for s in wb.sheetnames}
    d = baca_database(sh["DATABASE"])
    try:
        d["rab"], d["real_cost"] = baca_rab(sh["RAB"])
    except Exception:
        d["rab"], d["real_cost"] = [], 0
    # jadwal rencana: Re-Schedule (addendum) bila ada, lalu Time Schedule
    nama_add = next((n for n in ("SC ADD", "TS ADD", "RE SCHEDULE", "RESCHEDULE") if n in sh), None)
    nama_awal = next((n for n in ("TS", "SC") if n in sh), None)
    nama_ts = nama_add or nama_awal
    if not nama_ts:
        raise RuntimeError(f"Sheet jadwal (TS / SC / SC add) tidak ditemukan di {os.path.basename(path)}")
    d["sheet_jadwal"] = nama_ts
    d["ts"] = baca_ts(sh[nama_ts])
    # paket ber-addendum: simpan juga jadwal kontrak awal (dipakai minggu sebelum addendum)
    d["ts_kontrak"] = baca_ts(sh[nama_awal]) if (nama_add and nama_awal) else None
    d["sheet_jadwal_kontrak"] = nama_awal if nama_add else None
    # item & bobot untuk tabel Laporan Akhir: dari jadwal (ikut addendum); cadangan: RAB
    try:
        d["item"] = baca_item_jadwal(sh[nama_ts])
    except Exception:
        d["item"] = []
    if not any(x["jenis"] == "item" for x in d["item"]):
        d["item"] = d["rab"]
    # realisasi mingguan: gabungan semua sheet "Mingguan..." (mis. Mingguan = minggu I-VI,
    # Mingguan Add = minggu VII-XIV setelah addendum), disusun menurut nomor minggu
    per_minggu, minggu_add = {}, set()
    for n in sorted(x for x in sh if x.startswith("MINGGUAN")):
        hasil = baca_mingguan(sh[n])
        per_minggu.update(hasil)
        if "ADD" in n:
            minggu_add.update(hasil)
    d["minggu_add"] = minggu_add  # nomor minggu yang dilaporkan dengan jadwal addendum
    d["real"] = []
    k = 1
    while k in per_minggu:
        d["real"].append(per_minggu[k]); k += 1
    if not d["real"]:
        raise RuntimeError(f"Realisasi mingguan tidak terbaca di {os.path.basename(path)}")
    return d


# ----------------------------------------------------------------- turunan
def hitung(d, cfg):
    d["tgl_akhir"] = d["tglspk"] + dt.timedelta(days=d["waktu"] - 1)
    nweek = len(d["ts"][0]["minggu"]) if d["ts"] else 0
    rencana_kum, s = [], 0.0
    for i in range(nweek):
        s += sum(g["minggu"][i] for g in d["ts"]); rencana_kum.append(s)
    d["rencana_kum"] = rencana_kum
    d["rencana_kum_kontrak"] = None
    if d.get("ts_kontrak"):
        s, rk = 0.0, []
        for i in range(len(d["ts_kontrak"][0]["minggu"])):
            s += sum(g["minggu"][i] for g in d["ts_kontrak"]); rk.append(s)
        d["rencana_kum_kontrak"] = rk
    real = d["real"]
    idx = next((i for i, w in enumerate(real) if w["total"] >= 99.999), len(real) - 1)
    d["idx_selesai"] = idx
    d["progres_akhir"] = real[idx]["total"]
    d["deviasi_akhir"] = real[idx]["total"] - (rencana_kum[idx] if idx < len(rencana_kum) else 0)
    w = d["minggu"][idx]
    d["minggu_selesai"] = w["rom"]
    d["periode_selesai"] = periode(w["mulai"], w["sampai"])
    # jumlah bulan laporan (pembatas BULAN)
    akhir = w["sampai"]
    nb = 0
    for i, b in enumerate(d["bulan"]):
        if b["mulai"] <= akhir:
            nb = i + 1
    d["n_bulan"] = max(nb, 1)
    tl = parse_tgl(cfg.get("tanggal_laporan")) if cfg.get("tanggal_laporan") else d["tgl_akhir"]
    d["tgl_laporan"] = tl
    return d


def periode(a, b):
    if a.year == b.year:
        if a.month == b.month:
            return f"{a.day:02d} s/d {b.day:02d} {BULAN[b.month-1]} {b.year}"
        return f"{a.day:02d} {BULAN[a.month-1]} s/d {b.day:02d} {BULAN[b.month-1]} {b.year}"
    return f"{tgl_id(a)} s/d {tgl_id(b)}"


# ----------------------------------------------------------------- EXCEL
def fit_picture(ws, path, left, top, width, height, name=None):
    shp = ws.Shapes.AddPicture(os.path.abspath(path), False, True, left, top, -1, -1)
    shp.LockAspectRatio = True
    r = min(width / shp.Width, height / shp.Height)
    shp.Width = shp.Width * r
    shp.Left = left + (width - shp.Width) / 2
    shp.Top = top + (height - shp.Height) / 2
    shp.Placement = 1  # tertambat ke sel di kedua pojok (aman saat dicetak / PDF)
    if name:
        try:
            shp.Name = name
        except Exception:
            pass
    return shp


# ------------------------------------------------------------ rujukan gambar proyek (GUI)
# Logo, tanda tangan, ilustrasi, peta & foto dokumentasi yang dipilih di GUI TIDAK disalin: proyek hanya menyimpan
# path file aslinya di '<proyek>/proyek.json'. Path itu dipasang ke "folder maya" (src proyek & folder_paket) supaya
# pencarian gambar lama (cari_gambar_di, foto_slot, foto_minggu) tetap sama.
RUJUKAN = {}  # normcase(folder maya) -> {"gambar": {nama: path}, "foto": {k: {slot: path}}}


def _kunci_folder(folder):
    return os.path.normcase(os.path.abspath(folder))


def pasang_rujukan(data_app, proyek_json):
    """Isi RUJUKAN dari isi proyek.json: 'logo' {key: path} dan 'gambar' {file fisik: {ilustrasi, foto}}."""
    RUJUKAN.clear()
    if not data_app or not proyek_json:
        return
    logo = {k: v for k, v in (proyek_json.get("logo") or {}).items() if v}
    if logo:
        RUJUKAN[_kunci_folder(os.path.join(data_app, "src"))] = {"gambar": logo, "foto": {}}
    for fisik, g in (proyek_json.get("gambar") or {}).items():
        foto = {}
        for k, slot in (g.get("foto") or {}).items():
            try:
                foto[int(k)] = {int(i): p for i, p in (slot or {}).items() if p}
            except (TypeError, ValueError):
                continue
        RUJUKAN[_kunci_folder(folder_paket(data_app, fisik))] = {
            "gambar": {k: v for k, v in (g.get("ilustrasi") or {}).items() if v}, "foto": foto}


def muat_rujukan(data_app):
    """Baca '<data_app>/proyek.json' (bila ada) ke RUJUKAN."""
    RUJUKAN.clear()
    if not data_app:
        return
    try:
        with open(os.path.join(data_app, "proyek.json"), encoding="utf-8") as f:
            pasang_rujukan(data_app, json.load(f))
    except (OSError, ValueError):
        pass


def ada_rujukan(folder):
    return bool(folder) and _kunci_folder(folder) in RUJUKAN


def _ruj_foto(folder, k):
    """{slot: path} rujukan foto minggu k (None bila minggu itu tidak diatur di proyek)."""
    r = RUJUKAN.get(_kunci_folder(folder)) if folder else None
    if not r or k not in r["foto"]:
        return None
    return {i: p for i, p in sorted(r["foto"][k].items()) if 1 <= i <= 4 and os.path.exists(p)}


def cari_gambar(folder, nama):
    r = RUJUKAN.get(_kunci_folder(folder)) if folder else None
    if r and r["gambar"].get(nama) and os.path.exists(r["gambar"][nama]):
        return r["gambar"][nama]
    for ext in IMG_EXT:
        p = os.path.join(folder, nama + ext)
        if os.path.exists(p):
            return p
    return None


# Kotak sel (dibatasi garis border) untuk tiap slot gambar di sheet M (n).
# Gambar selalu dimuat DI DALAM kotak ini, tidak boleh melewati garis border.
KOTAK_SLOT = {
    "SLOT_LOGO_PERUSAHAAN": "C3:J10",
    "SLOT_LOGO_OPD": "R3:Z10",
    "SLOT_ILUSTRASI": "K12:Q37",
    "SLOT_PETA": "C39:J50",
    "SLOT_DOK_1": "D55:O72",
    "SLOT_DOK_2": "P55:Z72",
    "SLOT_DOK_3": "D74:O92",
    "SLOT_DOK_4": "P74:Z92",
}
JARAK_BORDER = 4  # pt, jarak gambar dari garis border


def kotak(ws, alamat, jarak=JARAK_BORDER):
    r = ws.Range(alamat)
    return (r.Left + jarak, r.Top + jarak, r.Width - 2 * jarak, r.Height - 2 * jarak)


def ganti_slot(ws, nama_slot, path):
    """Hapus kotak contoh di template, lalu pasang gambar di dalam kotak sel slot itu."""
    try:
        ws.Shapes(nama_slot).Delete()
    except Exception:
        pass
    if path:
        L, T, W, H = kotak(ws, KOTAK_SLOT[nama_slot])
        fit_picture(ws, path, L, T, W, H, nama_slot)
    return True


def cari_gambar_di(folders, nama):
    """Cari gambar di beberapa folder berurutan (folder paket dulu, lalu src/ bersama)."""
    for f in folders:
        if f:
            p = cari_gambar(f, nama)
            if p:
                return p
    return None


def foto_slot(folders, k):
    """Foto dokumentasi minggu k per SLOT {1..4: path} (susunan di laporan: 1 kiri atas, 2 kanan atas, 3 kiri bawah,
    4 kanan bawah). File 'foto_<n>.*' mengisi slot n (dari jendela Foto, diisi satu per satu); file lain mengisi slot
    yang masih kosong berurutan. Foto yang dipilih di GUI (rujukan proyek) langsung memakai nomor slotnya."""
    for f in folders:
        if f:
            r = _ruj_foto(f, k)
            if r is not None:
                return r
            if folder_dokumentasi(f, k):
                break
    slot, lain = {}, []
    for p in foto_minggu(folders, k):
        m = re.match(r"foto_(\d)\b", os.path.splitext(os.path.basename(p))[0], re.I)
        if m and 1 <= int(m.group(1)) <= 4 and int(m.group(1)) not in slot:
            slot[int(m.group(1))] = p
        else:
            lain.append(p)
    for i in range(1, 5):
        if i not in slot and lain:
            slot[i] = lain.pop(0)
    return slot


def foto_minggu(folders, k):
    for f in folders:
        if f:
            r = _ruj_foto(f, k)
            if r is not None:
                return list(r.values())
            hasil = folder_dokumentasi(f, k)
            if hasil:
                return hasil
    return []


ARAHAN_DEVIASI = ("Deviasi {dev}% (terlambat dari jadwal): penyedia jasa diinstruksikan menambah tenaga kerja "
                  "(tukang & pekerja) dan mengatur ulang waktu kerja (penjadwalan ulang, lembur / shift){lagi}.")


def catatan_minggu(d, cfg, k):
    """Catatan pengawas minggu ke-k: catatan isian (per minggu / default) + arahan bila deviasi negatif."""
    catatan = cfg.get("catatan_mingguan", {})
    teks = catatan.get(str(k)) or catatan.get("default") or ""
    if k - 1 < len(d["real"]):
        _, renc = jadwal_untuk(d, k)
        rencana = renc[k - 1] if k - 1 < len(renc) else 100.0
        dev = d["real"][k - 1]["total"] - rencana
        if dev < -0.0005 and d["real"][k - 1]["total"] < 99.9995:
            arahan = ARAHAN_DEVIASI.format(dev=f"{dev:.3f}".replace(".", ","),
                                           lagi=" serta menyusun rencana percepatan" if dev < -5 else "")
            teks = (teks + "\n" + arahan).strip()
    return teks


def folder_dokumentasi(src, k):
    base = os.path.join(src, "dokumentasi")
    for nm in (f"minggu_{k}", f"minggu {k}", f"Minggu {k}", f"M{k}", f"M ({k})", str(k), f"minggu_{ROMAWI[k]}"):
        p = os.path.join(base, nm)
        if os.path.isdir(p):
            return sorted(f for f in glob.glob(os.path.join(p, "*")) if f.lower().endswith(IMG_EXT))
    return []


def sub_kotak_ilustrasi(ws, i, n):
    """Bagi kotak ilustrasi per BARIS sel agar tiap gambar punya kotak sel sendiri."""
    r = ws.Range(KOTAK_SLOT["SLOT_ILUSTRASI"])
    r1, nb = r.Row, r.Rows.Count
    a, b = r1 + (i * nb) // n, r1 + ((i + 1) * nb) // n - 1
    c1, c2 = r.Column, r.Column + r.Columns.Count - 1
    return ws.Range(ws.Cells(a, c1), ws.Cells(b, c2))


def jepit_ke_sel(s, rng, maks=300):
    """Geser/kecilkan gambar sampai sel tambatan pojok kiri-atas & kanan-bawah berada
    di dalam rng. Excel menyimpan posisi gambar sebagai tambatan sel (dihitung dalam piksel),
    dan itulah yang dipakai saat dicetak / PDF, bukan nilai Top/Left dalam point."""
    r1, c1 = rng.Row, rng.Column
    r2, c2 = r1 + rng.Rows.Count - 1, c1 + rng.Columns.Count - 1
    s.LockAspectRatio = True
    for _ in range(maks):
        tl, br = s.TopLeftCell, s.BottomRightCell
        ubah = False
        if tl.Row < r1:
            s.Top = s.Top + 1; ubah = True
        if tl.Column < c1:
            s.Left = s.Left + 1; ubah = True
        if br.Row > r2 or br.Column > c2:
            cx, cy = s.Left + s.Width / 2, s.Top + s.Height / 2
            s.Width = s.Width * 0.98
            s.Left, s.Top = cx - s.Width / 2, cy - s.Height / 2
            ubah = True
        if not ubah:
            return True
    return False


def batas_tambatan(ws, rng):
    """Ukur kotak rng dalam 'ruang tambatan' Excel (yang dipakai saat cetak/PDF) memakai
    penanda kecil sementara + binary search. Hasil: (Left, Top, Width, Height) dalam point."""
    r1, c1 = rng.Row, rng.Column
    r2, c2 = r1 + rng.Rows.Count - 1, c1 + rng.Columns.Count - 1
    pr = ws.Shapes.AddShape(1, rng.Left + 5, rng.Top + 5, 1, 1)
    pr.Placement = 1

    def cari(set_pos, baca, target, lo, hi):
        # nilai terkecil v sehingga baca() >= target
        for _ in range(25):
            mid = (lo + hi) / 2
            set_pos(mid)
            if baca() >= target:
                hi = mid
            else:
                lo = mid
        return hi

    def set_top(v): pr.Top = v
    def set_left(v): pr.Left = v
    baris = lambda: pr.TopLeftCell.Row
    kolom = lambda: pr.TopLeftCell.Column
    try:
        pr.Left = rng.Left + 5
        atas = cari(set_top, baris, r1, max(rng.Top - 40, 0), rng.Top + 40)
        bawah_ref = ws.Cells(r2 + 1, c1).Top
        bawah = cari(set_top, baris, r2 + 1, bawah_ref - 40, bawah_ref + 40)
        pr.Top = rng.Top + 5
        kiri = cari(set_left, kolom, c1, max(rng.Left - 40, 0), rng.Left + 40)
        kanan_ref = ws.Cells(r1, c2 + 1).Left
        kanan = cari(set_left, kolom, c2 + 1, kanan_ref - 40, kanan_ref + 40)
    finally:
        pr.Delete()
    return kiri, atas, kanan - kiri, bawah - atas


def rapikan_gambar(wb, nama_sheet):
    """Pengecekan akhir: setiap gambar harus berada di dalam kotak sel slotnya."""
    gagal = []
    for nm_sheet in nama_sheet:
        ws = wb.Worksheets(nm_sheet)
        ilus = sorted(s.Name for s in ws.Shapes if s.Name.startswith("ILUSTRASI_"))
        for s in ws.Shapes:
            if s.Type != 13:
                continue
            if s.Name in ilus:
                rng = sub_kotak_ilustrasi(ws, ilus.index(s.Name), len(ilus))
            elif s.Name in KOTAK_SLOT:
                rng = ws.Range(KOTAK_SLOT[s.Name])
            else:
                continue
            L, T, W, H = batas_tambatan(ws, rng)
            m = JARAK_BORDER
            L, T, W, H = L + m, T + m, W - 2 * m, H - 2 * m
            s.LockAspectRatio = True
            rasio = s.Width / s.Height
            w_, h_ = (W, W / rasio) if W / rasio <= H else (H * rasio, H)
            s.Width = w_
            s.Left = L + (W - s.Width) / 2
            s.Top = T + (H - s.Height) / 2
            if not jepit_ke_sel(s, rng):
                gagal.append(f"{ws.Name}/{s.Name}")
    return gagal


def jadwal_untuk(d, k):
    """(kelompok, rencana_kumulatif) yang berlaku pada minggu ke-k (1-based).
    Paket ber-addendum: minggu sebelum minggu addendum pertama memakai jadwal KONTRAK awal,
    mulai minggu addendum pertama sampai selesai memakai jadwal ADDENDUM (re-schedule)."""
    if d.get("ts_kontrak") and d.get("minggu_add") and k < min(d["minggu_add"]):
        return d["ts_kontrak"], d["rencana_kum_kontrak"]
    return d["ts"], d["rencana_kum"]


def isi_baris_kelompok(ws, kelompok, nilai_progres):
    """Tulis NO / URAIAN / BOBOT / PROGRES per kelompok (baris 16..) sebagai nilai,
    sesuai jadwal yang berlaku (kontrak awal / addendum)."""
    for i in range(11):
        r = 16 + i
        if i < len(kelompok):
            g = kelompok[i]
            ws.Range(f"R{r}").Value = g["no"]
            ws.Range(f"S{r}").Value = g["nama"]
            ws.Range(f"Y{r}").Value = round(sum(g["minggu"]), 3)
            ws.Range(f"Z{r}").Value = round(nilai_progres.get(g["no"], 0.0), 3)
        else:
            for c in ("R", "S", "Y", "Z"):
                ws.Range(f"{c}{r}").Value = ""


def minggu_per_bulan(d, n):
    """[(no_bulan, info_bulan, [index minggu jadwal], [index minggu terealisasi])] sampai minggu selesai."""
    hasil = []
    for b, info in enumerate(d["bulan"], 1):
        jadwal = [i for i, w in enumerate(d["minggu"]) if info["mulai"] <= w["mulai"] <= info["sampai"]]
        real = [i for i in jadwal if i < n]
        if real:
            hasil.append((b, info, jadwal, real))
    return hasil


def buat_bulanan(wb, d, cfg, n, catatan, src):
    """Buat sheet 'B (b)' = rekap laporan mingguan dalam satu bulan (format sama dengan M).
    Realisasi = minggu terakhir yang terealisasi di bulan itu; rencana = minggu jadwal terakhir
    di bulan itu (sama seperti laporan bulanan di LAPORAN FISIK). Kembalikan {sheet: [foto]}."""
    m1 = wb.Worksheets("M (1)")
    daftar = minggu_per_bulan(d, n)
    hasil = {}
    nama_sheet = [w.Name for w in wb.Worksheets]
    posisi = wb.Worksheets("TS Add" if "TS Add" in nama_sheet else "TS")
    for urut, (b, info, jadwal, real) in enumerate(daftar):
        jml = wb.Worksheets.Count
        m1.Copy(None, posisi)
        ws = wb.Worksheets(posisi.Index + 1)
        if wb.Worksheets.Count != jml + 1:
            raise RuntimeError("Gagal menyalin sheet untuk laporan bulanan.")
        ws.Name = f"B ({b})"
        posisi = ws
        akhir_real = d["real"][real[-1]]
        i_renc = jadwal[-1]
        ws.Range("K8").Value = "BULANAN"
        ws.Range("R13").Value = "Bulan ke-"
        ws.Range("U13").Value = ROMAWI[b]
        ws.Range("V13").Value = f"({info['nama'] or ROMAWI[b]})"
        ws.Range("U14").Value = serial(info["mulai"])
        ws.Range("W14").Value = serial(info["sampai"])
        for i in range(21):
            ws.Cells(16 + i, 26).ClearContents()
        for i, g in enumerate(d["ts"]):
            ws.Cells(16 + i, 26).Value = round(akhir_real["group"].get(g["no"], 0.0), 3)
        renc_bulan = d["rencana_kum"]
        if d.get("ts_kontrak"):
            # bobot kelompok = jadwal yang berlaku pada minggu realisasi terakhir di bulan ini;
            # rencana = jadwal yang berlaku pada minggu jadwal terakhir di bulan ini
            kel, _ = jadwal_untuk(d, real[-1] + 1)
            isi_baris_kelompok(ws, kel, akhir_real["group"])
            _, renc_bulan = jadwal_untuk(d, i_renc + 1)
        ws.Range("Z41").Value = round(renc_bulan[i_renc], 3) if i_renc < len(renc_bulan) else 100
        # rencana bulan berikutnya
        if b < len(d["bulan"]):
            nb = d["bulan"][b]
            j_next = [i for i, w in enumerate(d["minggu"]) if nb["mulai"] <= w["mulai"] <= nb["sampai"]]
            ws.Range("R46").Value = f"RENCANA PROGRES BULAN KE- {ROMAWI[b + 1]}"
            _, renc_next = jadwal_untuk(d, j_next[-1] + 1) if j_next else (None, d["rencana_kum"])
            ws.Range("Y46").Value = (round(renc_next[j_next[-1]], 3)
                                     if j_next and j_next[-1] < len(renc_next) else 100)
        else:
            ws.Range("R46").Value = "RENCANA PROGRES BULAN BERIKUTNYA"
            ws.Range("Y46").Value = "-"
        terpakai = (min(info["sampai"], d["tgl_akhir"]) - d["tglspk"]).days + 1
        ws.Range("V49").Value = terpakai
        ws.Range("Z49").Value = max(d["waktu"] - terpakai, 0)
        item = []
        for i in real:
            item += d["real"][i]["dikerjakan"]
        uniq = list(dict.fromkeys(item))
        ws.Range("L39").Value = "\n".join("- " + x for x in uniq[:12]) if uniq else "-"
        teks_c = (cfg.get("catatan_bulanan", {}) or {}).get(str(b)) or catatan.get("default") or ""
        renc_b = renc_bulan[i_renc] if i_renc < len(renc_bulan) else 100.0
        dev_b = akhir_real["total"] - renc_b
        if dev_b < -0.0005 and akhir_real["total"] < 99.9995:  # arahan bila deviasi bulan ini negatif
            teks_c = (teks_c + "\n" + ARAHAN_DEVIASI.format(
                dev=f"{dev_b:.3f}".replace(".", ","),
                lagi=" serta menyusun rencana percepatan" if dev_b < -5 else "")).strip()
        ws.Range("R41").Value = teks_c
        ws.Range("R41").WrapText = True
        # foto: ambil bergiliran dari tiap minggu di bulan itu, maks. 4
        per_minggu = [foto_minggu(src, i + 1) for i in real]
        foto = []
        while len(foto) < 4 and any(per_minggu):
            for lst in per_minggu:
                if lst and len(foto) < 4:
                    foto.append(lst.pop(0))
        hasil[ws.Name] = foto
    return hasil


def ratakan_kurva(ts, nw):
    """Kurva S harus tepat pada garis tabel: titik minggu 0 di garis KIRI kolom Minggu I,
    titik minggu terakhir di garis KANAN kolom minggu terakhir, 0% di garis bawah area tabel
    (bawah baris 22) dan 100% di garis atas area tabel (atas baris 11).
    Caranya: sumbu dimunculkan tapi disembunyikan (tanpa label/garis), skala nilai dikunci 0-100,
    titik diletakkan DI garis kategori (bukan di tengah), lalu area plot diposisikan ke kotak sel
    yang diukur di ruang tambatan (sama dengan yang dipakai saat cetak/PDF)."""
    co = ts.ChartObjects(1)
    ch = co.Chart
    for el in (349, 353):  # msoElementPrimaryCategoryAxisShow / ValueAxisShow
        ch.SetElement(el)
    ax_n, ax_k = ch.Axes(2), ch.Axes(1)
    ax_n.MinimumScale, ax_n.MaximumScale = 0, 100
    ax_n.HasMajorGridlines = False
    ax_n.HasMinorGridlines = False
    ax_k.AxisBetweenCategories = False
    ax_k.HasMajorGridlines = False
    for ax in (ax_n, ax_k):
        ax.TickLabelPosition = -4142  # xlNone
        ax.MajorTickMark = -4142
        ax.MinorTickMark = -4142
        ax.Format.Line.Visible = 0
    try:
        ch.HasLegend = False
    except Exception:
        pass
    kol_akhir = ts.Cells(11, 5 + nw)  # kolom F = minggu 1
    L, T, W, H = batas_tambatan(ts, ts.Range(ts.Cells(11, 6), ts.Cells(22, 5 + nw)))
    # koordinat area plot relatif terhadap area grafik
    x0, y0 = co.Left + (co.Width - ch.ChartArea.Width) / 2, co.Top + (co.Height - ch.ChartArea.Height) / 2
    pa = ch.PlotArea
    for _ in range(3):  # Excel kadang menyesuaikan ulang setelah set pertama
        pa.InsideLeft = L - x0
        pa.InsideTop = T - y0
        pa.InsideWidth = W
        pa.InsideHeight = H
    # label 100% / 0% sejajar garis atas / bawah area kurva
    for sel, isi, va in (("T12", "", None), ("T21", "", None), ("T11", "100%", -4160), ("T22", "0%", -4107)):
        c = ts.Range(sel)
        c.NumberFormat = "@"  # teks, agar "100%" tidak diubah Excel menjadi angka 1
        c.Value = isi
        if va:
            c.VerticalAlignment = va
            c.HorizontalAlignment = -4108


def potong_minggu(ts, nw):
    """Template TS punya 14 kolom minggu (F..S). Kolom setelah minggu terakhir proyek disembunyikan, grafik
    dipersempit mengikuti tabel, dan legenda 'Garis Realisasi' (O31 + garisnya) digeser ke kolom yang tampak."""
    if nw >= 14:
        return
    kol_o = ts.Cells(31, 15)
    kanan_v = ts.Cells(1, 22).Left
    co = ts.ChartObjects(1)
    sisa_kanan = co.Left + co.Width - kanan_v  # jarak tepi kanan grafik terhadap awal kolom V
    legenda = []
    for sh in ts.Shapes:
        if sh.Name == co.Name or sh.Top < ts.Cells(29, 1).Top:
            continue
        if sh.Left + sh.Width > ts.Cells(1, 12).Left:  # bagian legenda realisasi (mulai kolom L)
            legenda.append((sh, sh.Left - kol_o.Left))
        sh.Placement = 3  # xlFreeFloating: tidak ikut mengecil saat kolom disembunyikan
    ts.Range(ts.Cells(1, 6 + nw), ts.Cells(1, 19)).EntireColumn.Hidden = True
    co.Width = max(50, ts.Cells(1, 22).Left + sisa_kanan - co.Left)
    if nw < 11:  # kolom O..P ikut tersembunyi -> geser legenda realisasi
        t = max(8, 6 + nw // 2)
        tujuan = ts.Cells(31, t)
        if t != 15:
            kol_o.Copy(tujuan)
            kol_o.ClearContents()
        for sh, dx in legenda:
            sh.Left = tujuan.Left + dx


def isi_ts(ts, kelompok, nw, peringatan, judul=None, realisasi_sampai=None):
    """Isi satu sheet kurva S: baris kelompok (no, uraian, bobot, rencana per minggu),
    format tanggal, rentang seri grafik. realisasi_sampai=k -> garis realisasi hanya s/d minggu k."""
    if len(kelompok) > 11:
        raise RuntimeError("Kelompok pekerjaan lebih dari 11 baris, template TS tidak cukup.")
    if judul:
        ts.Range("C3").Value = judul
    for i in range(11):
        r = 12 + i
        ts.Range(ts.Cells(r, 3), ts.Cells(r, 19)).ClearContents()
        if i < len(kelompok):
            g = kelompok[i]
            ts.Cells(r, 3).Value = g["no"]
            ts.Cells(r, 4).Value = g["nama"]
            ts.Cells(r, 5).Value = round(sum(g["minggu"]), 3)
            for j, v in enumerate(g["minggu"][:14]):
                if v:
                    ts.Cells(r, 6 + j).Value = round(v, 3)
    if realisasi_sampai is not None:
        for k in range(realisasi_sampai + 1, 15):
            ts.Cells(27, 5 + k).Formula = "=NA()"  # kolom F = minggu 1
    ts.Range("F9:S10").NumberFormat = "[$-421]dd mmm"
    try:
        potong_minggu(ts, nw)
    except Exception as e:
        peringatan.append(f"Kolom minggu berlebih di {ts.Name} tidak bisa dipotong ({e}).")
    kol_akhir = chr(ord("E") + nw)  # E = minggu 0
    try:
        ch = ts.ChartObjects(1).Chart
        for si, baris in ((1, 25), (2, 27)):
            ch.SeriesCollection(si).Values = ts.Range(f"E{baris}:{kol_akhir}{baris}")
    except Exception as e:
        peringatan.append(f"Rentang grafik kurva S ({ts.Name}) tidak bisa diatur otomatis ({e}).")
    try:
        ratakan_kurva(ts, nw)
    except Exception as e:
        peringatan.append(f"Posisi kurva S ({ts.Name}) tidak bisa diratakan ke garis tabel ({e}).")


def buat_excel(d, cfg, tpl_xlsm, out_xlsm, src, peringatan, label_paket=""):
    shutil.copyfile(tpl_xlsm, out_xlsm)
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.ScreenUpdating = False
    try:
        wb = xl.Workbooks.Open(os.path.abspath(out_xlsm))
        db = wb.Worksheets("Database")
        sk = cfg.get("spk_konsultan", {})
        tgl_k = parse_tgl(sk.get("tanggal")) or d["tglspk"]
        iu = cfg.get("informasi_umum") or {}
        db.Range("D3").Value = iu.get("pemberi_tugas") or d.get("opd", "")
        db.Range("D4").Value = re.sub(r"\s*\n\s*", "", iu.get("pekerjaan") or "") or d["pekerjaan"]
        # banyak paket: Lokasi = lokasi fisik paket ini; 1 paket: lokasi dari form kontrak pengawasan
        db.Range("D5").Value = (txt(d.get("lokasi")) if label_paket else None) or iu.get("lokasi") or txt(d.get("lokasi"))
        db.Range("D6").Value = iu.get("tahun") or d["tahun"]
        db.Range("D7").Value = iu.get("konsultan") or d.get("konsultan", "")
        db.Range("D8").Value = sk.get("nomor") or "-"
        db.Range("D9").Value = serial(tgl_k)
        nilai_k = re.sub(r"[^0-9,]", "", str(sk.get("nilai") or "")).split(",")[0]
        db.Range("D10").Value = float(nilai_k) if nilai_k else "-"
        db.Range("D11").Value = d.get("kontraktor", "")
        db.Range("D12").Value = txt(d.get("nospk"))
        db.Range("D13").Value = serial(d["tglspk"])
        db.Range("D14").Value = d["nilai"]
        db.Range("D15").Value = cfg.get("no_spmk") or txt(d.get("nospmk")) or "-"
        db.Range("D16").Value = d["waktu"]
        for col in ("D9", "D13"):
            db.Range(col).NumberFormat = "dd mmmm yyyy"
        # jadwal minggu (baris 19..36)
        for i in range(18):
            r = 19 + i
            if i < len(d["minggu"]):
                w = d["minggu"][i]
                db.Cells(r, 2).Value = w["rom"]
                db.Cells(r, 3).Value = w["nama"] or w["rom"]
                db.Cells(r, 4).Value = serial(w["mulai"])
                db.Cells(r, 5).Value = serial(w["sampai"])
                if not db.Cells(r, 6).HasFormula:
                    for c, f in ((6, f"=D{r}"), (7, f"=E{r}"), (8, f"=E{r}-D{r}+1"),
                                 (9, f"=I{r-1}+H{r}"), (10, f"=J{r-1}-H{r}")):
                        db.Cells(r, c).Formula = f
            elif r <= 32:
                db.Range(db.Cells(r, 2), db.Cells(r, 10)).ClearContents()

        # TS (kurva S). Paket ber-addendum -> 2 sheet: "TS" = jadwal awal (kontrak),
        # "TS Add" = jadwal addendum (re-schedule). Sheet disalin dari template TS sebelum diisi.
        ts = wb.Worksheets("TS")
        nw = min(len(d["minggu"]), 14)
        if d.get("ts_kontrak"):
            ts.Copy(None, ts)
            ts_add = wb.Worksheets(ts.Index + 1)
            ts_add.Name = "TS Add"
            awal_add = min(d["minggu_add"]) if d.get("minggu_add") else None
            isi_ts(ts, d["ts_kontrak"], nw, peringatan,
                   "REALISASI PELAKSANAAN - JADWAL AWAL (KONTRAK)", realisasi_sampai=(awal_add - 1) if awal_add else None)
            isi_ts(ts_add, d["ts"], nw, peringatan, "REALISASI PELAKSANAAN - JADWAL ADDENDUM")
        else:
            isi_ts(ts, d["ts"], nw, peringatan)
        for c in ("D9", "D13"):
            db.Range(c).NumberFormat = "[$-421]dd mmmm yyyy"
        db.Range("D19:G36").NumberFormat = "[$-421]dd mmmm yyyy"

        # M (1): beri nama unik pada slot gambar (nama default "Picture N" dinomori ulang
        # oleh Excel saat sheet disalin / gambar baru ditambahkan)
        m1 = wb.Worksheets("M (1)")
        nama_slot = {"Picture 1": "SLOT_LOGO_PERUSAHAAN", "Picture 2": "SLOT_LOGO_OPD",
                     "Picture 3": "SLOT_PETA", "Picture 4": "SLOT_ILUS_A", "Picture 5": "SLOT_ILUS_B",
                     "Picture 6": "SLOT_DOK_1", "Picture 7": "SLOT_DOK_2",
                     "Picture 8": "SLOT_DOK_3", "Picture 9": "SLOT_DOK_4"}
        for lama, baru in nama_slot.items():
            try:
                m1.Shapes(lama).Name = baru
            except Exception:
                pass
        # format tanggal Indonesia & sembunyikan baris kelompok kosong
        for c in ("F27", "F31"):
            m1.Range(c).NumberFormat = "[$-421]dd mmmm yyyy"
        for c in ("U14", "W14"):
            m1.Range(c).NumberFormat = "[$-421]dd mmm"
        # isian Informasi Umum rata atas agar sejajar dengan label & tanda ":"
        for c in ("E13", "F13", "F16", "F22"):
            m1.Range(c).MergeArea.VerticalAlignment = -4160
        for r in range(16, 27):
            tr = r - 4
            m1.Range(f"R{r}").Formula = f'=IF(TS!C{tr}="","",TS!C{tr})'
            m1.Range(f"S{r}").Formula = f'=IF(TS!D{tr}="","",TS!D{tr})'
            m1.Range(f"Y{r}").Formula = f'=IF(TS!C{tr}="","",TS!E{tr})'

        # hapus semua kotak contoh gambar sekarang; gambar asli dipasang PALING AKHIR
        # (setelah semua sel diisi & dihitung) agar posisinya mengikuti tinggi baris final
        for nm in nama_slot.values():
            try:
                m1.Shapes(nm).Delete()
            except Exception:
                pass
        logo_k = cari_gambar_di(src, "logo_perusahaan")
        logo_o = cari_gambar_di(src, "logo_opd")
        peta = cari_gambar_di(src, "peta_lokasi")
        for p, nm in ((logo_k, "logo_perusahaan"), (logo_o, "logo_opd"), (peta, "peta_lokasi")):
            if not p:
                peringatan.append(f"{label_paket}Gambar {nm} tidak ditemukan (slot dikosongkan).")
        ilus = [p for p in (cari_gambar_di(src, n) for n in ("1_denah", "2_tampak", "3_potongan")) if p]
        if not ilus:
            peringatan.append(f"{label_paket}Gambar ilustrasi (1_denah/2_tampak/3_potongan) tidak ditemukan.")

        # salin M (1) -> M (n)
        n = len(d["real"])
        for k in range(2, n + 1):
            jml = wb.Worksheets.Count
            # argumen posisi (Before=None, After=sheet); kwarg After diabaikan oleh pywin32
            m1.Copy(None, wb.Worksheets(jml))
            if wb.Worksheets.Count != jml + 1:
                raise RuntimeError("Gagal menyalin sheet M (1).")
            ws = wb.Worksheets(jml + 1)
            if ws.Name != f"M ({k})":
                ws.Name = f"M ({k})"
        catatan = cfg.get("catatan_mingguan", {})  # dipakai juga laporan bulanan
        diawasi = cfg.get("pekerjaan_diawasi", {})
        tanpa_foto = []
        for k in range(1, n + 1):
            ws = wb.Worksheets(f"M ({k})")
            if k > 1:
                ws.Cells.Replace("'M (1)'!", f"'M ({k})'!", 2)
            ws.Range("U13").Value = ROMAWI[k]
            rw = d["real"][k - 1]
            for i in range(21):
                ws.Cells(16 + i, 26).ClearContents()
            for i, g in enumerate(d["ts"]):
                ws.Cells(16 + i, 26).Value = round(rw["group"].get(g["no"], 0.0), 3)
            items = diawasi.get(str(k)) or rw["dikerjakan"]
            if isinstance(items, str):
                teks = items
            else:
                uniq = list(dict.fromkeys(items))
                teks = "\n".join("- " + x for x in uniq[:12]) if uniq else "-"
            ws.Range("L39").Value = teks
            ws.Range("L39").WrapText = True
            ws.Range("R41").Value = catatan_minggu(d, cfg, k)  # + arahan bila deviasi negatif
            ws.Range("R41").WrapText = True
            if d.get("ts_kontrak"):
                # paket ber-addendum: bobot & rencana sesuai jadwal yang berlaku pada minggu ini
                kel, renc = jadwal_untuk(d, k)
                isi_baris_kelompok(ws, kel, rw["group"])
                ws.Range("Z41").Value = round(renc[k - 1], 3) if k - 1 < len(renc) else 100
                if k < len(d["minggu"]):
                    _, renc_next = jadwal_untuk(d, k + 1)
                    ws.Range("Y46").Value = round(renc_next[k], 3) if k < len(renc_next) else 100
            if k >= len(d["minggu"]):
                # minggu terakhir jadwal: tidak ada minggu berikutnya (rumus template -> #REF!)
                ws.Range("R46").Value = "RENCANA PROGRES MINGGU BERIKUTNYA"
                ws.Range("Y46").Value = "-"
            if not foto_minggu(src, k):
                tanpa_foto.append(ROMAWI[k])
        if tanpa_foto:
            peringatan.append(f"{label_paket}Foto dokumentasi belum ada untuk minggu: " + ", ".join(tanpa_foto) +
                              " (taruh di dokumentasi/minggu_<nomor>/, maks. 4 foto).")

        # LAPORAN BULANAN: rekap minggu-minggu dalam satu bulan -> sheet B (b)
        foto_sheet = {f"M ({k})": foto_slot(src, k) for k in range(1, n + 1)}
        bulanan = buat_bulanan(wb, d, cfg, n, catatan, src)
        foto_sheet.update({nm: {i + 1: p for i, p in enumerate(lst)} for nm, lst in bulanan.items()})

        xl.CalculateFull()
        # sheet aktif membuat posisi gambar bergeser saat ScreenUpdating mati -> aktifkan sheet lain
        wb.Worksheets("Database").Activate()
        # pasang semua gambar di dalam kotak sel (setelah tinggi baris final)
        for nm_sheet, foto in foto_sheet.items():
            ws = wb.Worksheets(nm_sheet)
            # kunci tinggi baris agar Excel tidak menyesuaikan ulang saat file dibuka
            for r in range(1, 95):
                ws.Rows(r).RowHeight = ws.Rows(r).RowHeight
            for slot, p in (("SLOT_LOGO_PERUSAHAAN", logo_k), ("SLOT_LOGO_OPD", logo_o), ("SLOT_PETA", peta)):
                ganti_slot(ws, slot, p)
            if ilus:
                L, T, W, H = kotak(ws, KOTAK_SLOT["SLOT_ILUSTRASI"])
                h = H / len(ilus)
                for i, p in enumerate(ilus):
                    fit_picture(ws, p, L, T + i * h + (2 if i else 0), W, h - (2 if i else 0), f"ILUSTRASI_{i+1}")
            for i, slot in enumerate(("SLOT_DOK_1", "SLOT_DOK_2", "SLOT_DOK_3", "SLOT_DOK_4")):
                if foto.get(i + 1):  # slot sesuai nomor (slot kosong dibiarkan, foto lain tidak bergeser)
                    ganti_slot(ws, slot, foto[i + 1])
        gagal = rapikan_gambar(wb, list(foto_sheet))
        if gagal:
            peringatan.append("Gambar belum pas di dalam kotak sel: " + ", ".join(gagal))
        wb.Worksheets("Database").Activate()
        wb.Save()
        return wb, xl
    except Exception:
        try:
            xl.Quit()
        except Exception:
            pass
        raise


def ekspor_pdf(fn, path):
    """Ekspor PDF lewat Office; bila gagal (mis. nama/lokasi ditolak), ulang sekali ke nama sederhana di folder temp
    lalu dipindah ke `path`."""
    try:
        fn(os.path.abspath(path))
        return
    except Exception as e:  # noqa: BLE001
        pertama = e
    time.sleep(1)
    alt = os.path.join(tempfile.gettempdir(), f"lap_{os.getpid()}_{int(time.time() * 1000)}.pdf")
    try:
        fn(alt)
        shutil.move(alt, path)
    except Exception:  # noqa: BLE001
        raise RuntimeError(f"Gagal membuat PDF {os.path.basename(path)}: {pertama}. Tutup file PDF/Excel/Word hasil "
                           "sebelumnya yang masih terbuka, atau pilih folder hasil di disk lokal.") from pertama


def daftar_sheet_excel(path):
    """Kembalikan {'sheets': [...], 'minggu': [1, ...], 'bulan': [1, ...]} dari file Excel pengawasan."""
    hasil = {"sheets": [], "minggu": [], "bulan": []}
    if not path or not os.path.isfile(path):
        return hasil
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
        names = list(wb.sheetnames)
        wb.close()
    except Exception:  # noqa: BLE001
        return hasil
    hasil["sheets"] = names
    for nm in names:
        m = re.match(r"^([MB])\s*\((\d+)\)$", nm.strip(), re.I)
        if m:
            (hasil["minggu"] if m.group(1).upper() == "M" else hasil["bulan"]).append(int(m.group(2)))
    hasil["minggu"].sort()
    hasil["bulan"].sort()
    return hasil


def _salin_sheet_tersimpan(wb, xl, out_xlsx, lembar):
    """Salin sheet M (k) / B (b) lama di out_xlsx yang tidak ada di `lembar` ke `wb`,
    lalu bersihkan prefiks workbook eksternal agar rumus tetap terhubung ke TS & Database."""
    if not os.path.exists(out_xlsx):
        return set()
    lembar_set = set(lembar)
    try:
        r_wb = openpyxl.load_workbook(out_xlsx, read_only=True)
        lama_names = [s for s in r_wb.sheetnames if re.match(r"^[MB] \(\d+\)$", s) and s not in lembar_set]
        r_wb.close()
    except Exception:  # noqa: BLE001
        return set()
    if not lama_names:
        return set()
    tmp_dir = tempfile.mkdtemp(prefix="lap_pengawasan_lama_")
    tmp_old = os.path.join(tmp_dir, "lama.xlsx")
    shutil.copy2(out_xlsx, tmp_old)
    wb_old = None
    tersimpan = set()
    try:
        wb_old = xl.Workbooks.Open(os.path.abspath(tmp_old))
        tag_full = os.path.dirname(os.path.abspath(tmp_old)) + f"\\[{wb_old.Name}]"
        tag_ext = f"[{wb_old.Name}]"
        for s in lama_names:
            try:
                wb.Worksheets(s).Delete()
            except Exception:  # noqa: BLE001
                pass
            wb_old.Worksheets(s).Copy(None, wb.Worksheets(wb.Worksheets.Count))
            ws_baru = wb.Worksheets(wb.Worksheets.Count)
            if ws_baru.Name != s:
                try:
                    ws_baru.Name = s
                except Exception:  # noqa: BLE001
                    pass
            for tag in (tag_full, tag_ext):
                try:
                    ws_baru.Cells.Replace(tag, "", 2)
                except Exception:  # noqa: BLE001
                    pass
            tersimpan.add(ws_baru.Name)
    finally:
        if wb_old is not None:
            try:
                wb_old.Close(False)
            except Exception:  # noqa: BLE001
                pass
        shutil.rmtree(tmp_dir, ignore_errors=True)
    return tersimpan


def _urutkan_sheet(wb):
    def kunci(nama):
        u = nama.strip().upper()
        if u == "DATABASE":
            return (0, 0, "")
        if u == "TS":
            return (1, 0, "")
        if u == "TS ADD":
            return (2, 0, "")
        m = re.match(r"^(B|M)\s*\((\d+)\)$", u)
        if m:
            return (3 if m.group(1) == "B" else 4, int(m.group(2)), "")
        return (5, 0, u)

    urut = sorted((ws.Name for ws in wb.Worksheets), key=kunci)
    for pos, nm in enumerate(urut, 1):
        ws = wb.Worksheets(nm)
        if ws.Index != pos:
            ws.Move(wb.Worksheets(pos))


def selesai_excel(wb, xl, out_xlsx, pdf_dir, awalan="", lembar=None, lanjut=True):
    """Simpan .xlsx, dan (jika pdf_dir) ekspor PDF berurutan: TS, B (1..), M (1..).
    lembar: hanya ekspor/buat baru sheet periode ini (mis. ["M (7)"]); bila lanjut=True dan out_xlsx
    sudah ada, sheet M/B periode lain yang ada di out_xlsx tetap dipertahankan (sambung sheet).
    Kembalikan daftar path PDF sesuai urutan itu."""
    hasil = []
    try:
        if pdf_dir:
            nomor = lambda s: int(re.search(r"\((\d+)\)", s).group(1))
            nama = [ws.Name for ws in wb.Worksheets]
            urut = (["TS"] + (["TS Add"] if "TS Add" in nama else [])
                    + sorted((s for s in nama if s.startswith("B (")), key=nomor)
                    + sorted((s for s in nama if s.startswith("M (")), key=nomor))
            if lembar is not None:
                urut = [x for x in lembar if x in nama]
            for s in urut:
                p = os.path.join(pdf_dir, f"{awalan}{s}.pdf")
                ekspor_pdf(lambda q: wb.Worksheets(s).ExportAsFixedFormat(0, q), p)
                hasil.append(p)
        if lembar is not None:
            tersimpan = _salin_sheet_tersimpan(wb, xl, out_xlsx, lembar) if lanjut else set()
            simpan_mb = set(lembar) | tersimpan
            for ws in list(wb.Worksheets):
                if re.match(r"^[MB] \(\d+\)$", ws.Name) and ws.Name not in simpan_mb:
                    ws.Delete()
            _urutkan_sheet(wb)
            if tersimpan:
                xl.CalculateFull()
                wb.Worksheets("Database").Activate()
                log(f"    + menyambung Excel: mempertahankan {len(tersimpan)} sheet lama "
                    f"({', '.join(sorted(tersimpan))})")
        if os.path.exists(out_xlsx):
            cad_dir = os.path.join(os.path.dirname(os.path.abspath(out_xlsx)), "_cadangan")
            os.makedirs(cad_dir, exist_ok=True)
            nm_b, ext_b = os.path.splitext(os.path.basename(out_xlsx))
            try:
                shutil.copy2(out_xlsx, os.path.join(cad_dir, f"{nm_b} {dt.datetime.now():%Y%m%d-%H%M%S}{ext_b}"))
            except OSError:
                pass
        # simpan di folder temp lokal dulu, lalu dipindah (Excel gagal menyimpan langsung ke Google Drive / jaringan)
        tmp_x = os.path.join(tempfile.mkdtemp(prefix="lap_pengawasan_x_"), os.path.basename(out_xlsx))
        wb.SaveAs(os.path.abspath(tmp_x), 51)
        wb.Close(False)
        try:
            pindah_aman(tmp_x, out_xlsx)
        finally:
            shutil.rmtree(os.path.dirname(tmp_x), ignore_errors=True)
    finally:
        xl.Quit()
    return hasil


def pindah_aman(src, dst):
    """Pindahkan file hasil ke folder tujuan (timpa); pesan jelas bila file tujuan sedang dibuka."""
    os.makedirs(os.path.dirname(os.path.abspath(dst)), exist_ok=True)
    try:
        if os.path.exists(dst):
            os.remove(dst)
        shutil.copyfile(src, dst)
    except PermissionError:
        raise SystemExit(f"Tidak bisa menyimpan {dst}: file sedang dibuka. Tutup dulu lalu ulangi.")


# ----------------------------------------------------------------- WORD (python-docx untuk tabel)
def set_cell(cell, text):
    p = cell.paragraphs[0]
    for extra in cell.paragraphs[1:]:
        extra._element.getparent().remove(extra._element)
    runs = p.runs
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            r._element.getparent().remove(r._element)
    else:
        p.add_run(text)


HURUF = "abcdefghijklmnopqrstuvwxyz"


def set_paragraf(p, teks, tebal=None):
    """Ganti teks paragraf python-docx dengan mempertahankan format run pertama."""
    runs = p.runs
    if runs:
        runs[0].text = teks
        for r in runs[1:]:
            r._element.getparent().remove(r._element)
    else:
        p.add_run(teks)
    if tebal is not None:
        p.runs[0].bold = tebal


def isi_tabel_bobot(t_bobot, item):
    rows = t_bobot.rows
    tmpl = {"group": None, "item": None, "sub": None, "dash": None}
    for r in rows[1:-1]:
        no = r.cells[0].text.strip()
        if is_kelompok(no) and tmpl["group"] is None:
            tmpl["group"] = copy.deepcopy(r._tr)
        elif is_subkelompok(no) and tmpl["sub"] is None:
            tmpl["sub"] = copy.deepcopy(r._tr)
        elif no == "-" and tmpl["dash"] is None:
            tmpl["dash"] = copy.deepcopy(r._tr)
        elif no.isdigit() and tmpl["item"] is None:
            tmpl["item"] = copy.deepcopy(r._tr)
    tmpl["item"] = tmpl["item"] if tmpl["item"] is not None else tmpl["dash"]
    tmpl["dash"] = tmpl["dash"] if tmpl["dash"] is not None else tmpl["item"]
    total_tr = rows[-1]._tr
    for r in list(rows[1:-1]):
        r._tr.getparent().remove(r._tr)
    # kelompok yang punya sub-kelompok -> item bertanda "-"; lainnya dinomori ulang 1, 2, ...
    punya_sub, g = set(), None
    for x in item:
        if x["jenis"] == "group":
            g = x["no"]
        elif x["jenis"] == "sub":
            punya_sub.add(g)
    g, nomor = None, 0
    for x in item:
        if x["jenis"] == "group":
            g = x["no"]; nomor = 0; tr = copy.deepcopy(tmpl["group"]); no = x["no"]
        elif x["jenis"] == "sub":
            tr = copy.deepcopy(tmpl["sub"]); no = x["no"]
        elif g in punya_sub or x["anak"]:
            tr = copy.deepcopy(tmpl["dash"]); no = "-"
        else:
            nomor += 1
            tr = copy.deepcopy(tmpl["item"]); no = str(nomor)
        total_tr.addprevious(tr)
        row = docx.table._Row(tr, t_bobot)
        set_cell(row.cells[0], no)
        set_cell(row.cells[1], x["nama"])
        set_cell(row.cells[2], f"{pct(x['bobot'])} %")
    total_row = docx.table._Row(total_tr, t_bobot)
    tot = sum(x["bobot"] for x in item if x["jenis"] == "group")
    set_cell(total_row.cells[2], f"{pct(tot)} %")


def orang_tim(tim, cv, peran_utama):
    """Baris personil dari satu tim (konsultan / kontraktor)."""
    norm = lambda s: re.sub(r"[^a-z]", "", s.lower().replace("s.t", "st"))
    hasil = []
    if peran_utama == "konsultan":
        tl = tim.get("TEAM LEADER") or tim.get("DIREKTUR")
        if tl:
            hasil.append((tl, f"Team Leader ({cv})"))
        if tim.get("INSPECTOR"):
            hasil.append((tim["INSPECTOR"], f"Inspector ({cv})"))
        return hasil
    dirk, k3 = tim.get("DIREKTUR", ""), tim.get("K3", "")
    if dirk and k3 and norm(dirk) == norm(k3):
        hasil.append((dirk, f"Direktur / K3 ({cv})"))
    else:
        if dirk:
            hasil.append((dirk, f"Direktur ({cv})"))
        if k3:
            hasil.append((k3, f"K3 ({cv})"))
    if tim.get("PELAKSANA"):
        hasil.append((tim["PELAKSANA"], f"Pelaksana Lapangan ({cv})"))
    return hasil


def isi_tabel_laporan_akhir(path_in, path_out, paket, cfg):
    """paket: [(label, d)]. 1 paket -> seperti template. Banyak paket -> paragraf lokasi + tabel
    bobot diulang per paket (diberi judul 'a. <label>'), personil kontraktor tiap paket."""
    doc = docx.Document(path_in)
    multi = len(paket) > 1
    t_bobot = next(t for t in doc.tables if "BOBOT" in t.rows[0].cells[-1].text.upper())
    # paragraf "Pelaksanaan Pekerjaan ... berlokasi di ..." tepat sebelum tabel bobot
    p_lok = next(p for p in doc.paragraphs if "berlokasi di" in p.text)
    asli_p, asli_t = copy.deepcopy(p_lok._p), copy.deepcopy(t_bobot._tbl)
    blok = [(p_lok, t_bobot)]
    sisip_setelah = t_bobot._tbl
    for _ in paket[1:]:
        p_el, t_el = copy.deepcopy(asli_p), copy.deepcopy(asli_t)
        sisip_setelah.addnext(p_el)
        p_el.addnext(t_el)
        sisip_setelah = t_el
        blok.append((docx.text.paragraph.Paragraph(p_el, p_lok._parent), docx.table.Table(t_el, t_bobot._parent)))
    for i, ((label, d), (p, t)) in enumerate(zip(paket, blok)):
        kalimat = (f"Pelaksanaan Pekerjaan {d['pekerjaan']} berlokasi di {txt(d.get('lokasi'))}. "
                   "Jenis pekerjaan yang dilaksanakan adalah sebagai berikut:")
        set_paragraf(p, kalimat)
        if multi:
            judul = copy.deepcopy(p._p)
            p._p.addprevious(judul)
            pj = docx.text.paragraph.Paragraph(judul, p._parent)
            set_paragraf(pj, f"{HURUF[i]}. {label}", tebal=True)
            pj.paragraph_format.first_line_indent = 0
            pj.paragraph_format.space_before = docx.shared.Pt(6 if i == 0 else 12)
            pj.paragraph_format.keep_with_next = True
        p.paragraph_format.keep_with_next = True  # kalimat lokasi menempel ke tabelnya
        p.paragraph_format.keep_together = True   # dan tidak terbelah di pergantian halaman
        isi_tabel_bobot(t, d.get("item") or d["rab"])

    # tabel personil (3.1 Mobilisasi Personil Konsultan Supervisi): hanya tim konsultan pengawas
    t_p = next((t for t in doc.tables if "PERSONIL" in t.rows[0].cells[1].text.upper()), None)
    if t_p is not None:
        tmp = copy.deepcopy(t_p.rows[1]._tr)
        for r in list(t_p.rows[1:]):
            r._tr.getparent().remove(r._tr)
        d0 = paket[0][1]
        mulai = min(d["tglspk"] for _, d in paket)
        akhir = max(d["tgl_akhir"] for _, d in paket)
        baris = [(nm, jab, periode(mulai, akhir))
                 for nm, jab in orang_tim(d0["konsultan_tim"], d0.get("konsultan", ""), "konsultan")]
        for i, (nm, jab, per) in enumerate(baris, 1):
            tr = copy.deepcopy(tmp)
            t_p._tbl.append(tr)
            row = docx.table._Row(tr, t_p)
            for c, v in zip(row.cells, (str(i), nm, jab, per)):
                set_cell(c, v)
    doc.save(path_out)


# ----------------------------------------------------------------- WORD (COM untuk teks & textbox)
def iter_story(doc):
    for story in doc.StoryRanges:
        rng = story
        while rng is not None:
            yield rng
            try:
                rng = rng.NextStoryRange
            except Exception:
                rng = None


def word_replace(doc, pasangan):
    """Ganti teks di semua bagian dokumen (isi, header/footer, textbox)."""
    def ganti_di(rng0, lama, baru):
        rng = rng0.Duplicate
        for _ in range(500):
            f = rng.Find
            f.ClearFormatting()
            f.Text = lama
            f.MatchCase = True
            f.Forward = True
            f.Wrap = 0
            if not f.Execute():
                break
            rng.Text = baru
            rng.Collapse(0)  # lanjut setelah teks yang baru diganti

    shapes = list_shapes(doc)
    for lama, baru in pasangan:
        if not lama or lama == baru:
            continue
        for story in iter_story(doc):
            ganti_di(story, lama, baru)
        # textbox di dalam shape (termasuk shape dalam group)
        for shp in shapes:
            try:
                if not shp.TextFrame.HasText:
                    continue
                ganti_di(shp.TextFrame.TextRange, lama, baru)
            except Exception:
                continue


def list_shapes(doc):
    out = []
    def walk(shapes):
        for s in shapes:
            out.append(s)
            try:
                if s.Type == 6:
                    walk(s.GroupItems)
            except Exception:
                pass
    walk(doc.Shapes)
    for sec in doc.Sections:
        for hf in list(sec.Headers) + list(sec.Footers):
            try:
                walk(hf.Shapes)
            except Exception:
                pass
    return out


def gabung_kata(daftar):
    daftar = list(daftar)
    if len(daftar) <= 1:
        return "".join(daftar)
    return ", ".join(daftar[:-1]) + " dan " + daftar[-1]


def kalimat_progres(d):
    """'telah mencapai 100% pada Minggu ke-IX (periode ...), selesai lebih cepat ... dengan deviasi ...'"""
    prog, nw = d["progres_akhir"], len(d["minggu"])
    nilai = "100" if prog >= 99.999 else pct(prog)
    s = f"telah mencapai {nilai}% pada Minggu ke-{d['minggu_selesai']} (periode {d['periode_selesai']})"
    if prog >= 99.999:
        if d["idx_selesai"] < nw - 1:
            s += f", selesai lebih cepat dari target durasi kontrak {d['waktu']} hari kalender ({nw} Minggu)"
        else:
            s += f", selesai dalam durasi kontrak {d['waktu']} hari kalender ({nw} Minggu)"
    dev = d["deviasi_akhir"]
    if dev > 0.0005:
        s += f" dengan deviasi positif sebesar +{pct(dev)}%"
    elif dev < -0.0005:
        s += f" dengan deviasi negatif sebesar {pct(dev)}%"
    else:
        s += " tanpa deviasi terhadap rencana"
    return s


def pasangan_paket(paket):
    """Kalimat Laporan Akhir yang bergantung pada data fisik tiap paket. paket: [(label, d)]."""
    multi = len(paket) > 1
    pas = []
    # Bab IV 4.1 Evaluasi Progres
    lama = (f"progres fisik pekerjaan telah mencapai 100% pada {TPL['minggu_selesai']} "
            f"(periode {TPL['periode_selesai']}), selesai lebih cepat dari target durasi kontrak "
            f"{TPL['durasi']} dengan deviasi positif sebesar {TPL['deviasi']}.")
    if multi:
        baru = "progres fisik pekerjaan " + "; ".join(
            f"{HURUF[i]}) {lb} {kalimat_progres(d)}" for i, (lb, d) in enumerate(paket)) + "."
    else:
        baru = "progres fisik pekerjaan " + kalimat_progres(paket[0][1]) + "."
    pas.append((lama, baru))
    # Kesimpulan butir 2
    lama = (f"Progres fisik pekerjaan mencapai 100% pada {TPL['minggu_selesai']} dan dinyatakan selesai "
            "lebih cepat dari batas waktu pelaksanaan kontrak yang ditetapkan.")
    semua_cepat = all(d["idx_selesai"] < len(d["minggu"]) - 1 for _, d in paket)
    semua_100 = all(d["progres_akhir"] >= 99.999 for _, d in paket)
    waktu = "lebih cepat dari batas waktu" if semua_cepat else "dalam batas waktu"
    if multi:
        minggu = gabung_kata(f"Minggu ke-{d['minggu_selesai']} ({lb})" for lb, d in paket)
        baru = (f"Progres fisik pekerjaan mencapai 100% pada {minggu}, seluruhnya dinyatakan selesai "
                f"{waktu} pelaksanaan kontrak yang ditetapkan.")
    else:
        baru = (f"Progres fisik pekerjaan mencapai 100% pada Minggu ke-{paket[0][1]['minggu_selesai']} "
                f"dan dinyatakan selesai {waktu} pelaksanaan kontrak yang ditetapkan.")
    if semua_100:
        pas.append((lama, baru))
    if not multi:
        return pas
    # Kata Pengantar: daftar paket pekerjaan fisik
    pas.append((f"Paket Pekerjaan {TPL['pekerjaan']} pada {TPL['opd']}",
                "Paket Pekerjaan " + "; ".join(f"{HURUF[i]}) {d['pekerjaan']}" for i, (lb, d) in enumerate(paket))
                + f" pada {TPL['opd']}"))
    # Bab I 1.1: paket + penyedia masing-masing
    pas.append((f"{TPL['pekerjaan']} yang dilaksanakan oleh Penyedia {TPL['kontraktor']}",
                "; ".join(f"{HURUF[i]}) {d['pekerjaan']} yang dilaksanakan oleh Penyedia {d.get('kontraktor', '')}"
                          for i, (lb, d) in enumerate(paket)) + ","))
    # Bab I 1.1: aspek pengawasan
    pas.append((f"Dari aspek pengawasan Pekerjaan {TPL['pekerjaan']}, pelaksanaan fisik",
                f"Dari aspek pengawasan seluruh paket pekerjaan fisik ({gabung_kata(lb for lb, _ in paket)}), "
                "pelaksanaan fisik"))
    return pas


def pasangan_spk(d, cfg, nama_dok):
    """SPK yang dicantumkan di Cover & Laporan Akhir.
    cfg["spk_di_dokumen"] = "konsultan" (default bila spk_konsultan terisi) atau "kontraktor".
    Pasangan ini diproses SEBELUM pasangan umum (yang memakai SPK kontraktor)."""
    sk = cfg.get("spk_konsultan") or {}
    pilihan = cfg.get("spk_di_dokumen") or ("konsultan" if sk.get("nomor") else "kontraktor")
    if pilihan != "konsultan" or not sk.get("nomor"):
        return []
    tgl = parse_tgl(sk.get("tanggal")) or d["tglspk"]
    nilai_k = re.sub(r"[^0-9,]", "", str(sk.get("nilai") or "")).split(",")[0]
    if nama_dok == "LAPORAN AKHIR.docx":
        # kalimat pembuka Bab I: sebut jelas bahwa ini SPK konsultan untuk pengawasan
        lama = (f"Surat Perintah Kerja (SPK) Nomor {TPL['nospk']} Tanggal {TPL['tglspk']} "
                f"Untuk Paket Pekerjaan:")
        baru = (f"Surat Perintah Kerja (SPK) Konsultan Pengawas Nomor {sk['nomor']} "
                f"Tanggal {tgl_id(tgl)} untuk pengawasan Paket Pekerjaan:")
        return [(lama, baru)]
    pas = [(TPL["nospk"], sk["nomor"]), (TPL["tglspk"], tgl_id(tgl))]
    if nilai_k:
        pas.append((TPL["nilai"], rupiah(float(nilai_k))))
    # Cover: teks PEKERJAAN memakai nama pekerjaan kontrak konsultan (informasi_umum.pekerjaan)
    pek_k = re.sub(r"\s*\n\s*", "", (cfg.get("informasi_umum") or {}).get("pekerjaan") or "").strip()
    if nama_dok == "COVER.docx" and pek_k:
        pas.insert(0, (TPL["pekerjaan"], pek_k))
    return pas


def kota_dari(d, cfg):
    """Kota tempat penandatanganan: pengaturan 'kota', atau kabupaten/kota dari lokasi kontrak; '' bila tak ada."""
    if cfg.get("kota"):
        return cfg["kota"].strip()
    m = re.search(r"(?:Kabupaten|Kab\.|Kota)\s+([A-Za-z][A-Za-z .'-]*?)\s*(?:,|$|\(|Provinsi|Prov\.)",
                  txt(d.get("lokasi")), re.I)
    return m.group(1).strip().title() if m else ""


def pasangan_umum(d, cfg):
    pek = d["pekerjaan"]
    pek_tanpa_belanja = re.sub(r"^Belanja\s+", "", pek)
    kota = kota_dari(d, cfg)
    tl = d["tgl_laporan"]
    # Dua nama pekerjaan:
    #  - FISIK (konstruksi yang diawasi)  -> LAPORAN FISIK.xlsx, sheet Database "PEKERJAAN"
    #  - PENGAWASAN (kontrak konsultan)   -> konfigurasi_laporan.json, informasi_umum.pekerjaan
    pek_awas = re.sub(r"\s*\n\s*", "", (cfg.get("informasi_umum") or {}).get("pekerjaan") or "").strip()
    # Kesimpulan butir 1 menyebut pekerjaan PENGAWASAN ("Seluruh pekerjaan Pengawasan ...")
    konsultan = d.get("konsultan", "")
    return [
        (TPL["pekerjaan_pengawasan"], pek_awas or ("Pengawasan " + pek_tanpa_belanja)),
        (TPL["pekerjaan"], pek),
        (TPL["pekerjaan_tanpa_belanja"], pek_tanpa_belanja),
        (TPL["opd"], d.get("opd") or ""),
        (TPL["nospk"], txt(d.get("nospk"))),
        (TPL["tglspk"], tgl_id(d["tglspk"])),
        (TPL["nilai"], rupiah(d["nilai"])),
        (TPL["kontraktor"], d.get("kontraktor", "")),
        (TPL["konsultan"], konsultan),
        (TPL["konsultan_kapital"], konsultan.upper()),
        (TPL["kecamatan"], txt(d.get("lokasi"))),
        (TPL["tempat_tgl"], (f"{kota}, " if kota else "") + f"{BULAN[tl.month-1]} {tl.year}"),
        (TPL["bulan_mobilisasi"], f"bulan {BULAN[d['tgl_akhir'].month-1]} {d['tgl_akhir'].year}"),
        (TPL["nama_direktur"], d["konsultan_tim"].get("DIREKTUR", TPL["nama_direktur"])),
        (TPL["periode_selesai"], d["periode_selesai"]),
        (TPL["minggu_selesai"], f"Minggu ke-{d['minggu_selesai']}"),
        (TPL["durasi"], f"{d['waktu']} hari kalender ({len(d['minggu'])} Minggu)"),
        (TPL["deviasi"], ("+" if d["deviasi_akhir"] >= 0 else "") + pct(d["deviasi_akhir"]) + "%"),
    ]


def rasio_gambar(path):
    from PIL import Image
    with Image.open(path) as im:
        return im.width / im.height


def pasang_ttd(doc, path, tinggi=80):
    """Ganti kotak teks 'Tanda Tangan Direktur' dengan gambar ttd + stempel di posisi yang sama."""
    for shp in list(doc.Shapes):
        try:
            t = shp.TextFrame.TextRange.Text if shp.TextFrame.HasText else ""
        except Exception:
            continue
        if not any(k in t for k in TPL["ttd"]):
            continue
        par = shp.Anchor.Paragraphs(1)
        cx, cy = shp.Left + shp.Width / 2, shp.Top + shp.Height / 2
        rh, rv = shp.RelativeHorizontalPosition, shp.RelativeVerticalPosition
        shp.Delete()
        if not path:
            return False
        rng = par.Range
        rng.Collapse(1)
        ins = rng.InlineShapes.AddPicture(os.path.abspath(path), False, True)
        pic = ins.ConvertToShape()  # melayang, berjangkar di paragraf yang sama
        pic.LockAspectRatio = 0
        pic.Height = tinggi
        pic.Width = tinggi * rasio_gambar(path)
        pic.WrapFormat.Type = 3  # di depan teks
        pic.RelativeHorizontalPosition = rh
        pic.RelativeVerticalPosition = rv
        pic.Left = cx - pic.Width / 2
        pic.Top = cy - pic.Height / 2
        return True
    return False


def ganti_kop(doc, logo_opd):
    """Ganti kop instansi di cover/pembatas (logo + teks kop) dengan gambar logo_opd."""
    if not logo_opd:
        return 0
    rasio = rasio_gambar(logo_opd)
    # catat halaman tiap shape SEBELUM ada yang dihapus (shape terhapus tidak bisa dibaca lagi)
    grup, logo = [], []
    for s in list(doc.Shapes):
        try:
            if s.Type == 6 and s.Top < 150 and s.Width > 300:
                grup.append((s, s.Anchor.Information(3)))
            elif s.Type == 13 and s.Top < 150 and s.Width < 130 and s.Height < 130:
                logo.append((s, s.Anchor.Information(3)))
        except Exception:
            pass
    n = 0
    for g, hal in grup:
        lg = next((x for x, h in logo if h == hal), None)
        logo = [(x, h) for x, h in logo if x is not lg]
        kiri = lg.Left if lg else g.Left
        kanan = g.Left + g.Width
        atas = min(g.Top, lg.Top) if lg else g.Top
        tinggi = max(g.Top + g.Height, (lg.Top + lg.Height) if lg else 0) - atas
        lebar = kanan - kiri
        w, h = lebar, lebar / rasio
        if h > tinggi:
            h, w = tinggi, tinggi * rasio
        rng = g.Anchor
        rng.Collapse(1)
        pic = rng.InlineShapes.AddPicture(os.path.abspath(logo_opd), False, True).ConvertToShape()
        pic.LockAspectRatio = 0
        pic.Width, pic.Height = w, h
        pic.WrapFormat.Type = 3
        pic.RelativeHorizontalPosition = g.RelativeHorizontalPosition
        pic.RelativeVerticalPosition = g.RelativeVerticalPosition
        pic.Left = kiri + (lebar - w) / 2
        pic.Top = atas + (tinggi - h) / 2
        g.Delete()
        if lg:
            lg.Delete()
        n += 1
    return n


def ganti_logo_konsultan(doc, logo):
    """Logo konsultan di bagian bawah cover/pembatas (template: gambar kosong seukuran kotak logo) diganti logo
    perusahaan dari app, dipasang sebesar mungkin di kotak yang sama (rasio dijaga). -> jumlah yang diganti."""
    if not logo:
        return 0
    rasio = rasio_gambar(logo)
    n = 0
    for s in list(doc.Shapes):
        try:
            if not (s.Type == 13 and s.Top > 450 and s.Width > 150):
                continue
            kiri, atas, lebar, tinggi = s.Left, s.Top, s.Width, s.Height
            w, h = lebar, lebar / rasio
            if h > tinggi:
                h, w = tinggi, tinggi * rasio
            rng = s.Anchor
            rng.Collapse(1)
            pic = rng.InlineShapes.AddPicture(os.path.abspath(logo), False, True).ConvertToShape()
            pic.LockAspectRatio = 0
            pic.Width, pic.Height = w, h
            pic.WrapFormat.Type = 3
            pic.RelativeHorizontalPosition = s.RelativeHorizontalPosition
            pic.RelativeVerticalPosition = s.RelativeVerticalPosition
            pic.Left = kiri + (lebar - w) / 2
            pic.Top = atas + (tinggi - h) / 2
            s.Delete()
            n += 1
        except Exception:
            continue
    return n


def pecah_label(teks, maks=12):
    """Pecah label panjang menjadi maks. 2 baris yang seimbang."""
    kata = teks.split()
    if len(teks) <= maks or len(kata) < 2:
        return [teks]
    terbaik = None
    for i in range(1, len(kata)):
        a, b = " ".join(kata[:i]), " ".join(kata[i:])
        skor = max(len(a), len(b))
        if terbaik is None or skor < terbaik[0]:
            terbaik = (skor, [a, b])
    return terbaik[1]


def atur_break(doc, label):
    """Halaman pembatas: satu halaman per label (mis. ["LAMPIRAN", "<NAMA PAKET 1>", ...]).
    Template BREAK dipakai sebagai contoh halaman (kotak teks besar 'BULAN ...')."""
    n = len(label)
    def kotak_bulan():
        hasil = []
        for s in doc.Shapes:
            try:
                if s.TextFrame.HasText and s.TextFrame.TextRange.Text.strip().upper().startswith("BULAN"):
                    hasil.append(s)
            except Exception:
                pass
        hasil.sort(key=lambda s: s.Anchor.Start)
        return hasil
    ada = doc.ComputeStatistics(2)
    if n > ada:
        # gandakan halaman terakhir
        doc.Repaginate()
        start = doc.GoTo(1, 1, ada).Start
        src = doc.Range(start, doc.Content.End)
        src.Copy()
        for _ in range(n - ada):
            end = doc.Content
            end.Collapse(0)
            end.InsertBreak(7)
            end = doc.Content
            end.Collapse(0)
            end.Paste()
    elif n < ada:
        # hapus mulai dari paragraf page break penutup halaman ke-n sampai akhir dokumen
        # (gambar & kotak teks halaman n tertambat di paragraf sebelumnya, jadi tetap utuh)
        awal_berikut = doc.GoTo(1, 1, n + 1).Start
        ps = doc.Paragraphs
        potong = awal_berikut
        for i in range(1, ps.Count + 1):
            r = ps(i).Range
            if r.End == awal_berikut and "\x0c" in r.Text:
                potong = r.Start
                break
        doc.Range(potong, doc.Content.End).Delete()
    for s, teks in zip(kotak_bulan(), label):
        tr = s.TextFrame.TextRange
        # range milik kotak teks itu sendiri (doc.Range akan menunjuk ke badan dokumen)
        r = tr.Paragraphs(1).Range.Duplicate
        if r.Text.endswith("\r"):
            r.MoveEnd(1, -1)
        ukuran = r.Font.Size
        baris = pecah_label(teks.upper())
        r.Text = "\v".join(baris)  # \v = ganti baris di paragraf yang sama
        terpanjang = max(len(x) for x in baris)
        if terpanjang > 10:
            r.Font.Size = max(ukuran * 10 / terpanjang, ukuran * 0.45)
        if len(baris) > 1:
            s.Height = s.Height * 1.9


def nama_word(nama, out_dir):
    """Nama file Word hasil: 'Cover <folder>.docx', 'Laporan Akhir <folder>.docx', 'Pembatas <label> <folder>.docx',
    'Belakang <folder>.docx' (kunci internal tetap 'COVER.docx' dst.)."""
    jenis = {"COVER.docx": "Cover", "LAPORAN AKHIR.docx": "Laporan Akhir", "BELAKANG.docx": "Belakang"}.get(nama)
    if jenis is None and nama.startswith("BREAK - "):
        jenis = "Pembatas " + nama[len("BREAK - "):-len(".docx")]
    return nama_hasil(jenis or os.path.splitext(nama)[0], out_dir, ".docx")


def buat_word(d, cfg, tpl_dir, out_dir, src, pdf_dir, peringatan, label_break, paket=None):
    paket = paket or [("", d)]
    tahun = d["tahun"]
    umum = pasangan_umum(d, cfg)
    kendala = cfg.get("kendala") or []
    kerja_w = tempfile.mkdtemp(prefix="lap_pengawasan_w_")  # dokumen dikerjakan di sini lalu dipindah
    tmp_la = os.path.join(kerja_w, "~laporan_akhir_tmp.docx")
    isi_tabel_laporan_akhir(os.path.join(tpl_dir, "TEMPLATE LAPORAN AKHIR.docx"), tmp_la, paket, cfg)
    wd = win32.DispatchEx("Word.Application")
    wd.Visible = False
    wd.DisplayAlerts = 0
    hasil = {}
    try:
        daftar = [("TEMPLATE COVER.docx", "COVER.docx"),
                  (tmp_la, "LAPORAN AKHIR.docx")]
        # satu dokumen pembatas (1 halaman) per label: LAMPIRAN, lalu tiap paket fisik
        for lb in label_break:
            aman = re.sub(r'[<>:"/|?*]', "-", lb).strip()
            daftar.append(("TEMPLATE BREAK.docx", f"BREAK - {aman}.docx", lb))
        daftar.append(("TEMPLATE BELAKANG.docx", "BELAKANG.docx"))
        hasil["BREAK"] = []
        for item in daftar:
            sumber, nama = item[0], item[1]
            label_ini = item[2] if len(item) > 2 else None
            p_src = sumber if os.path.isabs(sumber) else os.path.join(tpl_dir, sumber)
            if not os.path.exists(p_src):
                peringatan.append(f"Template {sumber} tidak ada, dilewati.")
                continue
            p_out = os.path.join(out_dir, nama_word(nama, out_dir))
            hasil.setdefault("_docx", []).append(p_out)
            # dikerjakan di folder temp lokal, lalu dipindah ke folder hasil (Word gagal menyimpan ke Google Drive)
            p_kerja = os.path.join(kerja_w, os.path.basename(p_out))
            shutil.copyfile(p_src, p_kerja)
            doc = wd.Documents.Open(os.path.abspath(p_kerja))
            pas = pasangan_spk(d, cfg, nama) + list(umum)
            if nama == "COVER.docx":
                # isian Cover (pekerjaan, no/tgl/nilai SPK) ditulis KAPITAL semua
                kapital = {TPL["pekerjaan"], TPL["nospk"], TPL["tglspk"], TPL["nilai"]}
                pas = [(l, b.upper() if l in kapital else b) for l, b in pas]
            if nama == "LAPORAN AKHIR.docx":
                # kalimat per paket fisik diproses lebih dulu (sebelum penggantian umum)
                pas = pasangan_paket(paket) + pas
                if kendala:
                    pas.append((TPL["kendala"], kendala[0]))
                word_replace(doc, pas)
                if len(kendala) > 1:
                    tambah_kendala(doc, kendala)
                if not pasang_ttd(doc, cari_gambar_di(src, "tanda tangan direktur") or cari_gambar_di(src, "ttd_direktur")):
                    peringatan.append("Tanda tangan direktur tidak dipasang (file 'tanda tangan direktur.png' tidak ada).")
                bab_halaman_baru(doc)
                muatkan_kata_pengantar(doc)
            else:
                if label_ini is not None:
                    atur_break(doc, [label_ini])
                if cfg.get("ganti_kop_cover", True) and (nama == "COVER.docx" or label_ini is not None):
                    ganti_kop(doc, cari_gambar_di(src, "logo_opd"))
                if nama == "COVER.docx" or label_ini is not None:
                    try:
                        ganti_logo_konsultan(doc, cari_gambar_di(src, "logo_perusahaan"))
                    except Exception as e:  # noqa: BLE001
                        peringatan.append(f"Logo konsultan di {nama} tidak bisa dipasang ({e}).")
                pas.append((TPL["tahun"], tahun))
                word_replace(doc, pas)
            doc.Save()
            if pdf_dir:
                pp = os.path.join(pdf_dir, nama.replace(".docx", ".pdf"))
                ekspor_pdf(lambda q: doc.ExportAsFixedFormat(q, 17), pp)
                if label_ini is not None:
                    hasil["BREAK"].append(pp)
                else:
                    hasil[nama] = pp
            doc.Close(False)
            pindah_aman(p_kerja, p_out)
    finally:
        try:
            for dd in list(wd.Documents):
                dd.Close(0)
        except Exception:
            pass
        wd.Quit(0)
        shutil.rmtree(kerja_w, ignore_errors=True)
    return hasil


def muatkan_kata_pengantar(doc, maks=6):
    """Kata Pengantar (sebelum BAB I) harus muat 1 halaman beserta blok tanda tangannya.
    Jika meluber (mis. karena daftar banyak paket), jarak baris paragraf isi dikecilkan bertahap."""
    ps = doc.Paragraphs
    akhir = None
    for i in range(1, ps.Count + 1):
        if ps(i).OutlineLevel == 1 and ps(i).Range.Text.strip():
            akhir = i - 1
            break
    if not akhir:
        return
    isi = [ps(i) for i in range(1, akhir + 1)]
    awal_hal = isi[0].Range.Information(3)
    for _ in range(maks):
        doc.Repaginate()
        if isi[-1].Range.Information(3) == awal_hal:
            return
        for p in isi:
            if p.LineSpacingRule in (1, 2, 5) or p.LineSpacing > 12:
                p.LineSpacingRule = 5  # wdLineSpaceMultiple
                p.LineSpacing = max(p.LineSpacing * 0.92, 12)
            p.SpaceAfter = max(p.SpaceAfter * 0.7, 0)


def bab_halaman_baru(doc):
    """Setiap BAB (paragraf Heading 1 / outline level 1) wajib mulai di halaman baru.
    Page break manual tepat sebelum judul BAB dihapus agar tidak muncul halaman kosong."""
    ps = doc.Paragraphs
    judul = [ps(i) for i in range(1, ps.Count + 1) if ps(i).OutlineLevel == 1 and ps(i).Range.Text.strip()]
    for p in judul:
        sebelum = p.Previous()
        if sebelum is not None and "\x0c" in sebelum.Range.Text:
            hanya_break = sebelum.Range.Text.replace("\x0c", "").strip() == ""
            rng = sebelum.Range
            f = rng.Find
            f.ClearFormatting()
            f.Text = "^m"  # page break manual saja (bukan section break)
            f.Replacement.Text = ""
            f.Forward = True
            f.Wrap = 0
            f.Execute(Replace=2)
            if hanya_break:
                p.Previous().Range.Delete()  # paragraf kosong sisa page break
        p.PageBreakBefore = True
    return len(judul)


def tambah_kendala(doc, kendala):
    rng = doc.Content
    f = rng.Find
    f.Text = kendala[0]; f.MatchCase = True
    if f.Execute():
        p = rng.Paragraphs(1)
        for k in kendala[1:]:
            p.Range.InsertParagraphAfter()
            p = p.Next()
            r = p.Range
            r.MoveEnd(1, -1)
            r.Text = k


# ----------------------------------------------------------------- paket & PDF gabungan
def _xlsx_di(folder):
    return sorted(f for f in glob.glob(os.path.join(folder, "*.xlsx"))
                  if not os.path.basename(f).startswith("~$"))


def pilih_periode(spec, tersedia):
    """'7' / 'VII' / '5-7' / '1,3,5' / 'terakhir' / 'semua' -> daftar nomor yang tersedia (urut)."""
    tersedia = sorted(set(tersedia))
    spec = (spec or "semua").strip().lower()
    if not tersedia:
        return []
    if spec in ("semua", "all", "*"):
        return tersedia
    if spec in ("terakhir", "akhir", "last"):
        return [tersedia[-1]]
    def angka(x):
        x = x.strip().upper()
        if x.isdigit():
            return int(x)
        if x in ROMAWI:
            return ROMAWI.index(x)
        raise SystemExit(f"Periode tidak dikenali: '{x}'. Contoh: 7, 5-7, 1,3,5, terakhir, semua")
    pilih = set()
    for bag in spec.replace(";", ",").split(","):
        if not bag.strip():
            continue
        if "-" in bag:
            a, b = (angka(x) for x in bag.split("-", 1))
            pilih.update(range(min(a, b), max(a, b) + 1))
        else:
            pilih.add(angka(bag))
    return [k for k in tersedia if k in pilih]


def teks_periode(nomor):
    """[5,6,7] -> 'ke-V s.d. VII'; [1,3] -> 'ke-I, III'; [7] -> 'ke-VII'."""
    nomor = sorted(nomor)
    if not nomor:
        return ""
    if len(nomor) == 1:
        return f"ke-{ROMAWI[nomor[0]]}"
    if nomor == list(range(nomor[0], nomor[-1] + 1)):
        return f"ke-{ROMAWI[nomor[0]]} s.d. {ROMAWI[nomor[-1]]}"
    return "ke-" + ", ".join(ROMAWI[n] for n in nomor)


def saring_paket(paket, pilihan):
    """pilihan: daftar nama paket (boleh sebagian nama, tidak peka huruf besar). Kosong = semua."""
    pilihan = [x.strip().upper() for x in (pilihan or []) if x and x.strip()]
    if not pilihan:
        return paket
    hasil = [pk for pk in paket if any(x in (pk["label"] or pk["nama"] or "").upper() for x in pilihan)]
    if not hasil:
        raise SystemExit("Paket tidak ditemukan: " + ", ".join(pilihan) + ". Paket tersedia: "
                         + ", ".join(pk["label"] or "(1 paket)" for pk in paket))
    return hasil


LEWATI_FOLDER = {"LAPORAN PENGAWASAN", "LAPORAN FISIK", "PRESENTASI", "TEMPLATE", "SRC", "SCR", ".CLAUDE", "HASIL",
                 "_CADANGAN"}


def lokasi_data(path):
    """Folder yang dipilih pengguna -> (folder proyek, folder data fisik).
    Boleh memilih: folder proyek (berisi DATA FISIK/), folder DATA FISIK itu sendiri,
    atau folder apa saja yang berisi subfolder paket / file laporan fisik .xlsx."""
    path = os.path.abspath(path)
    for n in ("DATA FISIK", "FISIK"):
        if os.path.isdir(os.path.join(path, n)):
            return path, os.path.join(path, n)
    if os.path.basename(path).strip().upper() in ("DATA FISIK", "FISIK"):
        return os.path.dirname(path), path
    if os.path.exists(os.path.join(path, "LAPORAN FISIK.xlsx")):
        return path, None  # cara lama: <proyek>/LAPORAN FISIK.xlsx
    return path, path


def cari_file_data(nama, proyek, data_app=None):
    """DATA KONTRAK PENGAWASAN.txt / konfigurasi_laporan.json:
    <data_app> (diisi dari GUI) -> folder proyek -> folder skill."""
    for folder in (data_app, proyek, SKILL_DIR):
        if not folder:
            continue
        p = os.path.join(folder, nama)
        if os.path.exists(p):
            return p
    return None


def adalah_laporan_fisik(path):
    """True bila workbook berisi sheet Laporan Mingguan (laporan fisik) — mis. DATA KONTRAK.xlsx / RAB bukan."""
    try:
        wb = openpyxl.load_workbook(path, read_only=True)
        nama = {n.strip().upper() for n in wb.sheetnames}
        wb.close()
    except Exception:  # noqa: BLE001
        return False
    return any(n.startswith("MINGGUAN") for n in nama)


def _label_file(path):
    """Nama paket: LOKASI di sheet Database laporan fisik (cadangan: nama file tanpa 'LAPORAN FISIK - ')."""
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        nm_db = next((n for n in wb.sheetnames if n.strip().upper() == "DATABASE"), None)
        if nm_db:
            for row in wb[nm_db].iter_rows(min_row=1, max_row=20, max_col=3, values_only=True):
                if str(row[1] or "").strip().upper() == "LOKASI" and str(row[2] or "").strip():
                    wb.close()
                    return " ".join(str(row[2]).split())[:60]
        wb.close()
    except Exception:  # noqa: BLE001
        pass
    nm = os.path.splitext(os.path.basename(path))[0]
    nm = re.sub(r"^\s*LAPORAN FISIK\s*[-–]\s*", "", nm, flags=re.I).strip()
    return nm[:60] or "Paket"


def folder_foto_file(path):
    """Folder gambar & foto milik SATU file laporan fisik: '<folder file>/FOTO - <nama file>' (dokumentasi\\minggu_N,
    1_denah, peta_lokasi, ...) — tidak tercampur bila beberapa laporan fisik ada di folder yang sama."""
    return os.path.join(os.path.dirname(os.path.abspath(path)),
                        "FOTO - " + os.path.splitext(os.path.basename(path))[0])


def folder_paket(data_app, path):
    """Folder MAYA gambar & foto SATU paket (file laporan fisik) di proyek aplikasi: <proyek>/paket/<file>_<kode>.
    Tidak dibuat di disk; dipakai sebagai kunci RUJUKAN (path ilustrasi / peta / foto pilihan pengguna).
    Kode = sidik path file, sehingga file bernama sama di folder lain tidak tercampur."""
    import hashlib
    f = os.path.normcase(os.path.abspath(path))
    stem = re.sub(r"[^\w .-]+", " ", os.path.splitext(os.path.basename(path))[0]).strip()[:40] or "paket"
    return os.path.join(data_app, "paket", f"{stem}_{hashlib.sha1(f.encode('utf-8')).hexdigest()[:6]}")


def paket_dari_file(files, src_root=None, data_app=None):
    """Sumber = file laporan fisik yang dipilih langsung (tiap file = 1 paket). Gambar / foto paket dicari di
    rujukan proyek aplikasi (bila data_app = folder proyek; path pilihan di GUI), lalu folder foto milik file itu
    (folder_foto_file, cara lama), folder src / FOTO di sebelahnya, lalu src bersama."""
    paket = []
    for f in files:
        f = os.path.abspath(f)
        d = os.path.dirname(f)
        awal = [folder_paket(data_app, f)] if data_app else []
        src = [x for x in awal + [folder_foto_file(f)] + [os.path.join(d, y) for y in ("src", "scr", "FOTO")]
               if ada_rujukan(x) or os.path.isdir(x)]
        label = _label_file(f) if len(files) > 1 else ""
        paket.append({"nama": label, "label": label, "data": f, "src": src + [d, src_root]})
    return paket


def cari_paket(proyek, nama_data, src_root, base=None):
    """Data fisik ada di folder 'DATA FISIK' (atau 'FISIK'):
      - DATA FISIK/<lokasi>/<file>.xlsx  -> satu paket per subfolder (banyak paket fisik dalam
        1 kontrak pengawasan). Urutan = urutan nama folder; awalan 'a.', 'b.', '1.' boleh dipakai
        untuk mengatur urutan dan tidak ikut ditulis di halaman Break.
      - DATA FISIK/<file>.xlsx (tanpa subfolder) -> 1 paket.
    Gambar paket (denah, peta, dokumentasi) dicari di folder paket dulu, lalu di src/ bersama.
    Jika folder DATA FISIK tidak ada -> 1 paket dari <proyek>/LAPORAN FISIK.xlsx (cara lama)."""
    if base is None:
        base = next((os.path.join(proyek, n) for n in ("DATA FISIK", "FISIK")
                     if os.path.isdir(os.path.join(proyek, n))), None)
    paket = []
    if base:
        for nm in sorted(os.listdir(base), key=str.lower):
            folder = os.path.join(base, nm)
            if not os.path.isdir(folder) or nm.strip().upper() in LEWATI_FOLDER:
                continue
            xls = _xlsx_di(folder)
            if not xls:
                continue
            if len(xls) > 1:  # dikenali dari isinya (Database + TS + Mingguan), bukan file pertama
                isi = [f for f in xls if adalah_laporan_fisik(f)]
                pilih = [f for f in (isi or xls) if "LAPORAN FISIK" in os.path.basename(f).upper()]
                xls = pilih or isi or xls
            label = re.sub(r"^\s*[A-Za-z0-9]{1,2}[.)]\s+", "", nm).strip() or nm
            src_p = next((os.path.join(folder, x) for x in ("src", "scr", "FOTO")
                          if os.path.isdir(os.path.join(folder, x))), folder)
            paket.append({"nama": nm, "label": label, "data": xls[0], "src": [src_p, src_root]})
        if not paket:
            xls = _xlsx_di(base)
            if xls:
                paket.append({"nama": "", "label": "", "data": xls[0], "src": [base, src_root]})
    if not paket:
        paket.append({"nama": "", "label": "", "data": os.path.join(proyek, nama_data), "src": [src_root]})
    return paket


# folder skill (template/, src/, form bawaan). Di dalam .exe (PyInstaller) file bawaan ada di sys._MEIPASS.
SKILL_DIR = (getattr(sys, "_MEIPASS", "") if getattr(sys, "frozen", False)
             else os.path.dirname(os.path.dirname(os.path.abspath(__file__))))


def folder_template_src(proyek, template=None, data_app=None):
    """Template & gambar bersama (logo, tanda tangan).
    Gambar: <data_app>/src (diisi dari GUI) -> <proyek>/src -> <skill>/src.
    Template: --template -> <proyek>/template -> <skill>/template (bawaan)."""
    tpl = template or os.path.join(proyek, "template")
    if template and not os.path.isdir(template):
        sys.exit(f"Folder template tidak ditemukan: {template}")
    if not os.path.isdir(tpl):
        tpl = os.path.join(SKILL_DIR, "template")
    src = None
    if data_app and (ada_rujukan(os.path.join(data_app, "src")) or os.path.isdir(os.path.join(data_app, "src"))):
        src = os.path.join(data_app, "src")
    if src is None:
        src = next((os.path.join(proyek, n) for n in ("src", "scr", "FOTO")
                    if os.path.isdir(os.path.join(proyek, n))), None)
    if src is None and os.path.isdir(os.path.join(SKILL_DIR, "src")):
        src = os.path.join(SKILL_DIR, "src")
    return tpl, src


def gabung_pdf(urutan, keluar):
    """urutan: [(path_pdf, halaman_atau_None)] -> satu PDF."""
    import pymupdf
    hasil = pymupdf.open()
    for path, hal in urutan:
        with pymupdf.open(path) as sumber:
            halaman = range(sumber.page_count) if hal is None else [hal]
            for i in halaman:
                pg = sumber[i]
                kosong = (not pg.get_text().strip() and not pg.get_images() and not pg.get_drawings())
                if kosong:
                    continue  # mis. halaman ke-2 template Belakang yang kosong
                hasil.insert_pdf(sumber, from_page=i, to_page=i)
    hasil.save(keluar, garbage=3, deflate=True)
    n = hasil.page_count
    hasil.close()
    return n


# ----------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("proyek", nargs="?", default="",
                    help="Folder laporan fisik (DATA FISIK) atau folder proyek yang berisinya (atau pakai --file)")
    ap.add_argument("--file", action="append", default=[],
                    help="file laporan fisik .xlsx (boleh diulang; tiap file = 1 paket) — pengganti folder proyek")
    ap.add_argument("--output", default="LAPORAN PENGAWASAN",
                    help="nama folder hasil di dalam proyek, atau path lengkap folder hasil")
    ap.add_argument("--template", default="", help="folder template lain (default: <proyek>/template, lalu bawaan skill)")
    ap.add_argument("--data-app", default="", help="folder berisi DATA KONTRAK PENGAWASAN.txt, "
                    "konfigurasi_laporan.json dan src/ (logo, tanda tangan) dari GUI")
    ap.add_argument("--jenis", default="lengkap", choices=["lengkap", "mingguan", "bulanan", "akhir"],
                    help="lengkap = semua; mingguan / bulanan = PDF sheet M (n) / B (n) terpilih; "
                         "akhir = Cover + Laporan Akhir + Belakang")
    ap.add_argument("--minggu", default="semua", help="untuk --jenis mingguan: 7, 5-7, 1,3,5, terakhir, semua")
    ap.add_argument("--bulan", default="semua", help="untuk --jenis bulanan: 2, 1-3, terakhir, semua")
    ap.add_argument("--paket", action="append", default=[],
                    help="hanya paket ini (boleh diulang / sebagian nama). Default: semua paket")
    ap.add_argument("--tanpa-pdf", action="store_true", help="Jangan buat PDF gabungan")
    ap.add_argument("--hanya-pdf", action="store_true", help="Hasil PDF saja (Excel/Word bahan PDF dihapus)")
    ap.add_argument("--timpa", action="store_true",
                    help="Timpa Excel pengawasan dari awal (default: sambung/tambah sheet pada file yang ada)")
    ap.add_argument("--pdf", action="store_true", help=argparse.SUPPRESS)  # kompatibel versi lama
    ap.add_argument("--data", default="LAPORAN FISIK.xlsx")
    a = ap.parse_args()

    if not (a.proyek or a.file):
        sys.exit("Pilih file laporan fisik (--file) atau folder proyek.")
    proyek, base_fisik = (os.path.dirname(os.path.abspath(a.file[0])), None) if a.file else lokasi_data(a.proyek)
    if win32 is None:
        sys.exit("Butuh pywin32 + Microsoft Excel & Word (Windows): pip install --user pywin32")
    data_app = os.path.abspath(a.data_app) if a.data_app else None
    muat_rujukan(data_app)
    tpl_dir, src_root = folder_template_src(proyek, os.path.abspath(a.template) if a.template else None, data_app)
    if not os.path.isdir(tpl_dir):
        sys.exit(f"TIDAK DITEMUKAN: {tpl_dir}")
    paket = saring_paket(paket_dari_file(a.file, src_root, data_app) if a.file else
                         cari_paket(proyek, a.data, src_root, base_fisik), a.paket)
    for pk in paket:
        if not os.path.exists(pk["data"]):
            sys.exit(f"TIDAK DITEMUKAN: {pk['data']}")
    multi = len(paket) > 1 or bool(paket[0]["nama"])

    kpath = cari_file_data("konfigurasi_laporan.json", proyek, data_app)
    if not kpath:
        kpath = os.path.join(SKILL_DIR, "konfigurasi_laporan.json")
        with open(kpath, "w", encoding="utf-8") as f:
            json.dump(KONFIG_DEFAULT, f, ensure_ascii=False, indent=2)
        log(f"Dibuat file konfigurasi baru: {kpath}")
    with open(kpath, encoding="utf-8") as f:
        cfg = {**KONFIG_DEFAULT, **json.load(f)}
    fpath = cari_file_data(FORM_KONTRAK, proyek, data_app)
    if fpath:
        isian = baca_form_kontrak(fpath)
        cfg = terapkan_form(cfg, isian)
        log(f"Data kontrak pengawasan dibaca dari '{fpath}' ({len([v for v in isian.values() if v])} isian).")
    else:
        log(f"Form '{FORM_KONTRAK}' tidak ada; memakai data kontrak dari konfigurasi_laporan.json.")

    out_dir = os.path.join(proyek, a.output)
    os.makedirs(out_dir, exist_ok=True)
    # PDF per sheet / dokumen diekspor ke folder TEMP lokal (Excel/Word gagal menulis ke folder Google Drive / jaringan
    # yang baru dibuat: "Document not saved"); hanya PDF gabungan akhir yang ditulis ke folder hasil
    shutil.rmtree(os.path.join(out_dir, "~pdf_sementara"), ignore_errors=True)  # sisa versi lama
    pdf_dir = None if a.tanpa_pdf else tempfile.mkdtemp(prefix="lap_pengawasan_pdf_")
    peringatan = []
    tpl_x = os.path.join(tpl_dir, "Laporan Pengawasan.xlsm")
    if not os.path.exists(tpl_x):
        sys.exit("Template 'Laporan Pengawasan.xlsm' tidak ada.")

    log(f"1/4 Membaca LAPORAN FISIK ({len(paket)} paket) ...")
    for pk in paket:
        pk["d"] = hitung(baca_laporan_fisik(pk["data"]), cfg)
        d = pk["d"]
        log(f"    {pk['label'] or 'paket'}: {len(d['ts'])} kelompok, {len(d['real'])} minggu realisasi, "
            f"progres {d['progres_akhir']:.3f}% di Minggu {d['minggu_selesai']}")

    jenis = a.jenis
    if jenis in ("lengkap", "mingguan", "bulanan"):
        log("2/4 Membuat Laporan Pengawasan (Excel: TS, Bulanan, Mingguan) ...")
        # Excel (laporan mingguan & bulanan) -> subfolder per paket; Word & PDF tetap di root folder hasil.
        # File Excel lama yang dulu tersimpan langsung di root dibersihkan agar tidak dobel.
        for f in glob.glob(os.path.join(out_dir, "Laporan Pengawasan*.xls[mx]")):
            try:
                os.remove(f)
            except OSError:
                peringatan.append(f"File lama tidak bisa dihapus (sedang dibuka?): {os.path.basename(f)}")
        terpilih = []
        for i, pk in enumerate(list(paket)):
            lembar = None
            if jenis == "mingguan":
                no = pilih_periode(a.minggu, range(1, len(pk["d"]["real"]) + 1))
                lembar = [f"M ({k})" for k in no]
            elif jenis == "bulanan":
                no = pilih_periode(a.bulan, [b for b, _, _, _ in minggu_per_bulan(pk["d"], len(pk["d"]["real"]))])
                lembar = [f"B ({b})" for b in no]
            if lembar is not None:
                if not lembar:
                    peringatan.append(f"{pk['label'] or 'Paket'}: tidak ada {jenis} yang cocok dengan periode "
                                      f"'{a.minggu if jenis == 'mingguan' else a.bulan}', paket dilewati.")
                    paket.remove(pk)
                    continue
                terpilih += no
                log(f"    {pk['label'] or 'paket'}: {', '.join(lembar)}")
            nama = f"Laporan Pengawasan {pk['label']}" if multi else nama_hasil("Laporan Pengawasan", out_dir, "")
            lbl = f"[{pk['label']}] " if multi else ""
            folder_x = out_dir  # langsung di folder output yang diset (tanpa subfolder)
            # hasil cukup .xlsx (tanpa makro): template diisi di salinan kerja di folder sementara, lalu disimpan
            # sebagai .xlsx di folder hasil; salinan kerja dihapus. .xlsm sisa versi lama di folder hasil dibuang.
            lama = os.path.join(folder_x, nama + ".xlsm")
            if os.path.exists(lama):
                try:
                    os.remove(lama)
                except OSError:
                    peringatan.append(f"File lama tidak bisa dihapus (sedang dibuka?): {os.path.basename(lama)}")
            kerja_dir = tempfile.mkdtemp(prefix="lap_pengawasan_")
            try:
                wb, xl = buat_excel(pk["d"], cfg, tpl_x, os.path.join(kerja_dir, "kerja.xlsm"), pk["src"], peringatan,
                                    lbl)
                tujuan_x = os.path.join(kerja_dir if a.hanya_pdf else folder_x, nama + ".xlsx")
                pk["xlsx"] = None if a.hanya_pdf else tujuan_x
                pk["pdf"] = selesai_excel(wb, xl, tujuan_x, pdf_dir, f"{i:02d} ", lembar,
                                          lanjut=(not a.timpa and not a.hanya_pdf))
            finally:
                shutil.rmtree(kerja_dir, ignore_errors=True)
        if not paket:
            sys.exit("Tidak ada paket dengan periode yang dipilih.")

    if jenis in ("lengkap", "akhir"):
        log("3/4 Membuat dokumen Word (Cover, Laporan Akhir" + (", Break" if jenis == "lengkap" else "")
            + ", Belakang) ...")
        label_break = (["LAMPIRAN"] + ([pk["label"] for pk in paket] if multi else [])) if jenis == "lengkap" else []
        word_pdf = buat_word(paket[0]["d"], cfg, tpl_dir, out_dir, paket[0]["src"], pdf_dir, peringatan, label_break,
                             [(pk["label"].title() if multi else "", pk["d"]) for pk in paket])

    if pdf_dir:
        log("4/4 Menggabungkan PDF ...")
        if jenis == "lengkap":
            urutan = [(word_pdf["COVER.docx"], None), (word_pdf["LAPORAN AKHIR.docx"], None),
                      (word_pdf["BREAK"][0], None)]
            for i, pk in enumerate(paket, 1):
                if multi:
                    urutan.append((word_pdf["BREAK"][i], None))
                urutan += [(p, None) for p in pk["pdf"]]
            urutan.append((word_pdf["BELAKANG.docx"], None))
            nama_pdf = nama_hasil("Laporan Pengawasan", out_dir, ".pdf")
        elif jenis == "akhir":
            urutan = [(word_pdf[n], None) for n in ("COVER.docx", "LAPORAN AKHIR.docx", "BELAKANG.docx")
                      if n in word_pdf]
            nama_pdf = nama_hasil("Laporan Akhir", out_dir, ".pdf")
        else:
            urutan = [(p, None) for pk in paket for p in pk["pdf"]]
            per = teks_periode(sorted(set(terpilih)))
            nama_pdf = nama_hasil(f"Pengawasan {jenis.title()} {per}", out_dir, ".pdf")
        if len(paket) == 1 and multi and jenis != "lengkap":
            nama_pdf = nama_pdf[:-4] + f" {paket[0]['label']}.pdf"
        keluar = os.path.join(out_dir, nama_pdf)
        try:
            hal = gabung_pdf(urutan, keluar)
        except Exception as e:
            sys.exit(f"Gagal menyimpan {keluar} (sedang dibuka?): {e}")
        shutil.rmtree(pdf_dir, ignore_errors=True)
        log(f"    {os.path.basename(keluar)}: {hal} halaman")
        log(f"Selesai: {keluar}")
        if a.hanya_pdf:  # format PDF saja: Excel & Word hanya bahan PDF -> dihapus
            buang = [pk["xlsx"] for pk in paket if pk.get("xlsx")]
            if jenis in ("lengkap", "akhir"):
                buang += word_pdf.get("_docx", [])
            for f in buang:
                try:
                    os.remove(f)
                    d_ = os.path.dirname(f)
                    if d_ != out_dir and os.path.isdir(d_) and not os.listdir(d_):
                        os.rmdir(d_)
                except OSError:
                    peringatan.append(f"Tidak bisa menghapus {os.path.basename(f)} (sedang dibuka?)")
            log(f"    format PDF saja: {len(buang)} file Excel/Word bahan PDF dihapus")

    log("Selesai. Isi folder:")
    for f in sorted(os.listdir(out_dir)):
        log("    - " + f)
        if os.path.isdir(os.path.join(out_dir, f)):
            for g in sorted(os.listdir(os.path.join(out_dir, f))):
                log("        - " + g)
    if peringatan:
        log("\nPERINGATAN:")
        for p in peringatan:
            log("  * " + p)
    if not cfg.get("spk_konsultan", {}).get("nomor"):
        log("  * No. SPK konsultan belum diisi di DATA KONTRAK PENGAWASAN.txt (ditulis '-').")


if __name__ == "__main__":
    main()
