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
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import buat_laporan as bl  # noqa: E402
import laporan_fisik as lf  # noqa: E402

ROMAWI = bl.ROMAWI
HARI = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"]
txt = bl.txt


# ----------------------------------------------------------------- salin blok (nilai + format)
def _rumus_lokal(f, baris, kolom):
    """True bila rumus hanya merujuk sel di dalam blok (tanpa sheet lain / nama range)."""
    from openpyxl.formula.tokenizer import Tokenizer
    try:
        tok = Tokenizer(f)
    except Exception:
        return False
    b_min, b_max, k_min, k_max = min(baris), max(baris), min(kolom), max(kolom)
    ada_ref = False
    for t in tok.items:
        if t.type != "OPERAND" or t.subtype != "RANGE":
            continue
        if "!" in t.value:
            return False
        for bag in t.value.replace("$", "").split(":"):
            m = re.fullmatch(r"([A-Z]{1,3})(\d+)", bag)
            if not m:
                return False  # nama range (mis. =pekerjaan) -> pakai nilai
            c = openpyxl.utils.column_index_from_string(m.group(1))
            r = int(m.group(2))
            if not (b_min <= r <= b_max and k_min <= c <= k_max):
                return False
            ada_ref = True
    return ada_ref


def salin_blok(src, dst, baris, kolom, baris0, kolom0, nilai_override=None, src_rumus=None):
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
            if src_rumus is not None:
                f = src_rumus.cell(r, c).value
                if isinstance(f, str) and f.startswith("=") and _rumus_lokal(f, baris, kolom):
                    from openpyxl.formula.translate import Translator
                    v = Translator(f, origin=s.coordinate).translate_formula(d.coordinate)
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
TEMPLATE_HARIAN = os.path.join(bl.SKILL_DIR, "template", "TEMPLATE HARIAN.xlsx")
# nama range di template harian -> label di kolom B sheet Database (cadangan bila nama range tidak ada)
LABEL_DATABASE = {"pekerjaan": "PEKERJAAN", "lokasi": "LOKASI", "nospk": "NO. SPK", "tglspak": "TANGGAL SPK",
                  "nilaispk": "NILAI SPK", "kontraktor": "PENYEDIA/ KONTRAKTOR", "konsultan": "KONSULTAN PENGAWAS",
                  "inspector": "INSPECTOR", "petugask3": "K3", "pelaksana": "PELAKSANA"}


def nilai_nama(wbv, nama):
    """Nilai nama range (mis. 'pekerjaan') di workbook laporan fisik; cadangan: cari label di sheet Database."""
    dn = wbv.defined_names.get(nama) or next((v for k, v in wbv.defined_names.items() if k.lower() == nama.lower()),
                                             None)
    if dn is not None:
        try:
            for s, c in dn.destinations:
                if s in wbv.sheetnames and ":" not in c:
                    return wbv[s][c.replace("$", "")].value
        except Exception:
            pass
    label = LABEL_DATABASE.get(nama.lower())
    nm_db = next((n for n in wbv.sheetnames if n.strip().upper() == "DATABASE"), None)
    if label and nm_db:
        ws = wbv[nm_db]
        for r in range(1, min(ws.max_row, 80) + 1):
            for c in range(1, 4):
                if txt(ws.cell(r, c).value).upper() == label:
                    return ws.cell(r, c + 1).value
    return None


def rujukan_nama(wbv, nama):
    """Rujukan sel absolut nama range (mis. 'pekerjaan' -> "'Database'!$C$5") di workbook laporan fisik, atau None."""
    dn = wbv.defined_names.get(nama) or next((v for k, v in wbv.defined_names.items() if k.lower() == nama.lower()),
                                             None)
    if dn is None:
        return None
    try:
        for sh, c in dn.destinations:
            if sh in wbv.sheetnames and ":" not in c:
                return "'" + sh.replace("'", "''") + "'!" + ("$" + c.lstrip("$") if "$" in c else
                                                           openpyxl.utils.absolute_coordinate(c))
    except Exception:  # noqa: BLE001
        pass
    return None


def _link(ref):
    """Rumus link (kosong / 0 tampil spasi)."""
    return f'=IF(OR({ref}="",{ref}=0)," ",{ref})'


def _sheet_bantu(wb_out, nama, wbv=None):
    """Sheet tersembunyi bernama sama dengan sheet sumber (Database / Mingguan), berisi NILAI sheet sumber (kolom
    A:J), supaya rumus link di file sementara sah & PDF-nya terisi; saat digabung ke file laporan, rujukannya
    diarahkan ke sheet asli (sheet bantu ini tidak disalin)."""
    if nama in wb_out.sheetnames:
        return
    ws = wb_out.create_sheet(nama)
    ws.sheet_state = "hidden"
    if wbv is not None and nama in wbv.sheetnames:
        for baris in wbv[nama].iter_rows(min_col=1, max_col=10):
            for c in baris:
                if c.value not in (None, "") and not isinstance(c, openpyxl.cell.cell.MergedCell):
                    ws.cell(c.row, c.column, c.value)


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


# ----------------------------------------------------------------- penjadwalan harian
URUT_BETON = (("besi", 1), ("pembesian", 1), ("bekisting", 2), ("begesting", 2), ("beton", 3), ("cor", 3),
              ("bongkar", 4))
# kata kunci pekerjaan -> kata kunci nama alat di sheet Harian (dipakai bila AHSP tidak mengisi alat)
ALAT_PEKERJAAN = (
    (("beton", "cor", "rabat"), ("molen", "ember", "sekop", "cangkul", "bak")),
    (("besi", "pembesian"), ("gunting baja", "gerinda", "tang")),
    (("bekisting", "begesting", "kayu", "kuda-kuda", "usuk", "reng", "nok", "lisplank", "listplank"),
     ("gergaji", "palu", "bor")),
    (("galian", "urugan", "timbunan", "tanah"), ("cangkul", "sekop", "linggis")),
    (("pasangan", "pasang batu", "bata", "plester", "acian", "rabatan", "keramik", "paving"),
     ("cetok", "bak", "sekop", "waterpas", "ember")),
    (("cat", "pengecatan"), ("kuas", "roll")),
    (("baja ringan", "atap", "spandek", "bubungan", "kap ", "rangka"), ("bor", "gerinda", "gunting", "tangga")),
    (("bongkar", "pembongkaran"), ("linggis", "palu", "gergaji")),
)
SELALU_ALAT = ("meteran",)
# kata kunci pekerjaan -> jenis tukang (dipakai bila AHSP belum diisi: jumlah tukang dari data harian asli
# dibagi ulang ke jenis tukang yang sesuai pekerjaan hari itu)
TUKANG_PEKERJAAN = (
    (("cat", "pengecatan", "plamir"), "tukang cat"),
    (("besi", "pembesian", "baja ringan", "rangka atap", "kap "), "tukang besi"),
    (("bekisting", "begesting", "kayu", "kuda-kuda", "usuk", "reng", "nok", "lisplank", "listplank", "kusen",
      "pintu", "jendela", "plafon"), "tukang kayu"),
    (("pasangan", "pasang batu", "bata", "plester", "acian", "keramik", "plint", "rabat", "beton", "cor",
      "pondasi", "paving", "pasang"), "tukang batu"),
)


def _rank_elemen(nama):
    """Urutan di dalam satu elemen beton: pembesian -> bekisting -> beton -> bongkar."""
    n = nama.lower()
    bagian = n.split(" - ", 1)[1] if " - " in n else n
    return next((r for k, r in URUT_BETON if k in bagian), 0)


def jadwal_minggu(pekerjaan, hari_kerja, ambang=0.2):
    """pekerjaan: [(urut, nama, vol_minggu, satuan, bobot_minggu, kelompok)] berurutan.
    hari_kerja: daftar tanggal kerja. Pekerjaan dikerjakan BERURUTAN: tiap item mendapat rentang hari
    sebanding porsi bobotnya minggu ini (minimal ½ hari), item kecil boleh berbagi hari.
    Kembalikan {tanggal: [(nama, vol_hari, satuan, kelompok)]} dan {nama: tanggal mulai}."""
    D = len(hari_kerja)
    if not D or not pekerjaan:
        return {}, {}
    # urutkan: kategori yang di lapangan biasanya lebih dulu dikerjakan lebih dulu (bank pola: pengalaman laporan
    # fisik selesai, mis. galian/beton sebelum plafon/kusen/cat); di dalam kategori: urutan baris laporan, dan di
    # dalam satu elemen beton: besi -> bekisting -> beton. Tanpa bank pola: urutan baris laporan saja.
    try:
        import pola_jadwal as pj
        lapangan = (lambda nm: round(pj.urutan(nm), 2)) if pj.muat_bank() else (lambda nm: 0)
    except Exception:  # noqa: BLE001
        lapangan = lambda nm: 0  # noqa: E731

    def kunci(x):
        urut, nama = x[0], x[1]
        induk = nama.split(" - ", 1)[0] if " - " in nama else None
        return (lapangan(induk or nama),
                min(p[0] for p in pekerjaan if induk and p[1].startswith(induk + " - ")) if induk else urut,
                _rank_elemen(nama) if induk else 0, urut)
    pk = sorted(pekerjaan, key=kunci)
    total = sum(max(p[4], 1e-9) for p in pk)
    dur = [max(0.5, max(p[4], 1e-9) / total * D) for p in pk]
    skala = D / sum(dur)
    dur = [x * skala for x in dur]
    hasil, mulai, t = {h: [] for h in hari_kerja}, {}, 0.0
    for p, du in zip(pk, dur):
        a, b = t, t + du
        t = b
        porsi = []
        for i, h in enumerate(hari_kerja):
            ov = max(0.0, min(b, i + 1) - max(a, i))
            if ov > 1e-9:
                porsi.append((h, ov))
        kuat = [x for x in porsi if x[1] >= min(ambang, du)] or [max(porsi, key=lambda x: x[1])]
        jml = sum(x[1] for x in kuat)
        for h, ov in kuat:
            hasil[h].append((p[1], p[2] * ov / jml, p[3], p[5]))
        mulai[p[1]] = kuat[0][0]
    return hasil, mulai


def tgl_indo(t):
    return f"{t.day:02d} {bl.BULAN[t.month - 1]} {t.year}"


def hari_drop(mulai, libur=None):
    """H-1 sebelum mulai; bila jatuh hari Minggu atau tanggal libur, mundur ke hari sebelumnya."""
    libur = libur or {}
    h = mulai - dt.timedelta(days=1)
    for _ in range(14):
        if h.weekday() != 6 and h not in libur:
            return h
        h -= dt.timedelta(days=1)
    return h


def baca_libur(spec):
    """'17-08-2026=HUT RI; 2026-08-18; 25 Desember 2026=Natal' -> {datetime: keterangan}."""
    hasil = {}
    for bag in re.split(r"[;\n]+", spec or ""):
        if not bag.strip():
            continue
        tgl, _, ket = bag.partition("=")
        t = bl.parse_tgl(tgl.strip())
        if not t:
            raise SystemExit(f"Tanggal libur tidak dikenali: '{tgl.strip()}'. Tulis seperti 17-08-2026 atau "
                             "17 Agustus 2026")
        hasil[dt.datetime(t.year, t.month, t.day)] = ket.strip()
    return hasil


# isian Laporan Harian dari aplikasi (data proyek): {"YYYY-MM-DD": {pekerjaan [[nama, vol, sat]], tenaga {jenis: n},
# bahan [[nama, jml, sat]], alat [[nama, jml, sat]], cuaca}} menimpa hasil hitung hari itu; HARIAN_REKAM (dict) bila
# diisi menampung rencana tiap hari hasil hitung (dipakai aplikasi untuk menampilkan & mengedit Laporan Harian).
HARIAN_TIMPA = {}
HARIAN_REKAM = None


def gen_harian(wbv, d, wb_out, minggu, libur=None, judul_sheet=None, ahsp_data=None, catatan=None, ai=None,
               lokasi=None, link=False):
    """Satu sheet berisi laporan harian semua tanggal pada minggu-minggu terpilih (1 halaman per hari),
    memakai template harian bawaan (sama untuk semua paket). Aturan (aturan_harian.py):
    kop & nama Inspector/Pelaksana dari sheet Mingguan; volume minggu dibagi ke hari kerja berurutan;
    tenaga = koefisien x volume hari itu; cuaca Cerah; alat sesuai pekerjaan hari itu (aturan / AI lokal).
    link=True (digabung ke file laporan itu sendiri): kop & tanda tangan = rumus link ke Database, nama & satuan
    pekerjaan = link ke sheet Mingguan. Angka 0 tidak ditampilkan."""
    import aturan_harian as ar
    ahsp_data = ahsp_data or {}  # {nama item: {"tenaga": {..}, "bahan": [(n, sat, koef)], "alat": [(n, sat, koef)]}}
    libur = libur or {}
    catatan = catatan if catatan is not None else []
    if not os.path.exists(TEMPLATE_HARIAN):
        catatan.append(f"Template harian tidak ditemukan: {TEMPLATE_HARIAN}")
        return None
    src = openpyxl.load_workbook(TEMPLATE_HARIAN)["Harian"]
    idx = indeks_harian(src)
    if not idx:
        return None
    r0, c0 = idx[min(idx)]
    tinggi = 42
    kolom = list(range(c0 - 1, c0 + 16))
    # --- 1. kop dari sheet Mingguan (cadangan: nama range / sheet Database)
    kop = ar.kop_mingguan(wbv, txt)
    for k in ("pekerjaan", "lokasi", "nospk", "tglspak", "nilaispk", "kontraktor", "konsultan", "inspector",
              "pelaksana", "petugask3"):
        if kop.get(k) in (None, ""):
            v = nilai_nama(wbv, k)
            if v not in (None, ""):
                kop[k] = v
    kurang = [k for k in ("pekerjaan", "nospk", "kontraktor", "inspector", "pelaksana") if not kop.get(k)]
    if kurang:
        catatan.append("Data kop/tanda tangan belum diisi (Database / sheet Mingguan): " + ", ".join(kurang))
    # rumus link ke Database (nama range file laporan -> rujukan sel langsung)
    rumus_kop = {}
    if link:
        for k in ("pekerjaan", "lokasi", "nospk", "tglspak", "nilaispk", "kontraktor", "konsultan", "inspector",
                  "pelaksana", "petugask3"):
            ref = rujukan_nama(wbv, k)
            if not ref:
                continue
            _sheet_bantu(wb_out, ref.split("!")[0].strip("'").replace("''", "'"), wbv)
            if k == "tglspak":
                rumus_kop[k] = f'=IF(N({ref})=0," ",TEXT({ref},"[$-421]dd mmmm yyyy"))'
            elif k == "nilaispk":
                rumus_kop[k] = f'=IF(N({ref})=0," ",{ref})'
            elif k in ("inspector", "pelaksana", "petugask3"):  # nama bergaris bawah: kosong, bukan spasi
                rumus_kop[k] = f'=IF(OR({ref}="",{ref}=0),"",{ref})'
            else:
                rumus_kop[k] = _link(ref)
    if isinstance(kop.get("tglspak"), (dt.date, dt.datetime)):
        kop["tglspak"] = tgl_indo(kop["tglspak"])
    # posisi label di template (relatif blok)
    LBL_KOP = (("PEKERJAAN", "pekerjaan"), ("LOKASI", "lokasi"), ("NO. SPK", "nospk"), ("TGL. SPK", "tglspak"),
               ("NILAI SPK", "nilaispk"), ("PENYEDIA", "kontraktor"), ("KONSULTAN PENGAWAS", "konsultan"))
    pos_kop = []
    for r in range(r0 + 1, r0 + 8):  # baris kop saja (bukan kepala tabel "PEKERJAAN YANG DILAKSANAKAN")
        for c in kolom:
            lb = txt(src.cell(r, c).value).upper()
            for awal, k in LBL_KOP:
                if lb.startswith(awal) and "YANG" not in lb:
                    pos_kop.append((r, c + 2, k))
    pos_ttd, pos_cuaca = [], []
    for r in range(r0 + 28, r0 + tinggi):
        for c in kolom:
            lb = txt(src.cell(r, c).value).upper()
            k = {"INSPECTOR": "inspector", "PELAKSANA": "pelaksana", "PETUGAS K3": "petugask3"}.get(lb)
            if k:
                pos_ttd.append((r - 1, c, k))
            if lb == "CUACA":
                pos_cuaca.append((r, c + 1))
    # --- progres per item per minggu (dari sheet Mingguan)
    nama_kel = {g["no"]: g["nama"].strip() for g in d["ts"]}
    # pekerjaan yang sama di beberapa lokasi (kelompok) -> nama diberi lokasi, mis. "... Tempat Ikat Sapi 1"
    kel_per_nama = {}
    for nm, (it, _) in d["mingguan_item"].items():
        for x in it:
            kel_per_nama.setdefault(x["nama"], set()).add(x["kelompok"])

    def tampil(x):
        if len(kel_per_nama.get(x["nama"], ())) < 2 or not nama_kel.get(x["kelompok"]):
            return x["nama"]
        lok = re.sub(r"^\s*PEKERJAAN\s+", "", nama_kel[x["kelompok"]], flags=re.I).strip().title()
        return f"{x['nama']} {lok}"
    basis = {}  # nama tampil -> nama item di laporan fisik (kunci AHSP / telusur)
    asal = {}  # nama tampil -> (sheet Mingguan, baris, baris induk, akhiran lokasi) untuk rumus link
    item_minggu = {}
    for nm, (it, _) in d["mingguan_item"].items():
        for x in it:
            nt = tampil(x)
            basis[nt] = x["nama"]
            asal[nt] = (nm, x["baris"], x.get("baris_induk"), nt[len(x["nama"]):])
            for k, m in x["minggu"].items():
                v = lf.angka(m["ini"])
                if v and v > 0:
                    vol = lf.angka(x["volume"]) or 0
                    bobot_mg = (v / vol * x["bobot"]) if vol else 0.0
                    item_minggu.setdefault(k, {})[nt] = (x["baris"], nt, v, x["satuan"], bobot_mg, x["kelompok"])
    ahsp_data = dict(ahsp_data)
    for nt, nb in basis.items():
        if nt != nb and nb in ahsp_data:
            ahsp_data[nt] = ahsp_data[nb]
    lebar_blok, n_hari, lembar = len(kolom), 0, []
    lokasi = lokasi if lokasi is not None else {}  # {nama item: [(sheet, sel, tanggal)]} untuk link di sheet noted
    tanpa_koef, tanpa_bahan = set(), set()
    rencana_minggu, semua_tgl, jadwal_semua = [], set(), []
    # --- 2. jadwal SEMUA minggu (volume minggu dibagi ke hari kerja): dasar stok & drop bahan; sheet harian hanya
    #        untuk minggu terpilih
    for k in range(1, len(d["minggu"]) + 1):
        w = d["minggu"][k - 1]
        tanggal = [dt.datetime(t.year, t.month, t.day) for t in
                   (w["mulai"] + dt.timedelta(days=i) for i in range((w["sampai"] - w["mulai"]).days + 1))]
        kerja = [t for t in tanggal if t not in libur]  # semua hari kerja, kecuali tanggal libur
        pekerjaan = sorted((item_minggu.get(k) or {}).values())
        # lama tiap item sebanding BEBAN KERJA (OH tukang+pekerja dari AHSP x volume), bukan bobot biaya, supaya
        # jumlah regu per hari rata. Item tanpa koefisien: bobot dikonversi dengan rasio OH/bobot item lain.
        ohs = []
        for p in pekerjaan:
            koef, _ = ar.koefisien(p[1], p[3], ahsp_data)
            ohs.append(sum(v for t, v in koef.items() if t not in (ar.KT, ar.M)) * p[2] if koef else None)
        ada = [(o, p[4]) for o, p in zip(ohs, pekerjaan) if o]
        rasio = (sum(o for o, _ in ada) / max(sum(b for _, b in ada), 1e-9)) if ada else None
        beban = [p[:4] + ((o if o else (p[4] * rasio if rasio else p[4])),) + p[5:] for o, p in zip(ohs, pekerjaan)]
        per_hari, _ = jadwal_minggu(beban, kerja)
        jadwal_semua.append((k, tanggal, per_hari))
        if k in minggu:
            rencana_minggu.append((k, tanggal, per_hari))
            semua_tgl.update(tanggal)
    # --- bahan: kebutuhan per minggu (volume x koefisien), STOK & drop H-1 (pasir/batu per truk 8 m3, lainnya per
    #     satuan beli, dibulatkan ke atas)
    import bahan_mingguan as bm
    drop, rekap_bahan, upah = bm.simulasi(jadwal_semua, ahsp_data, lambda t: hari_drop(t, libur))
    for nt in {nt for k in item_minggu for nt in item_minggu[k]}:
        e = ahsp_data.get(nt)
        if not e or not e.get("bahan"):
            tanpa_bahan.add(nt)
    sumber_item = {nt: (ahsp_data.get(nt) or {}).get("asal") or
                   "tidak ada analisa: tenaga minimum 1 tukang + 1 pekerja, bahan tidak dihitung"
                   for k in item_minggu for nt in item_minggu[k]}
    bm.tulis_breakdown(wb_out, [(k,) for k, *_ in jadwal_semua if item_minggu.get(k)], item_minggu, ahsp_data,
                       sumber_item, rekap_bahan, upah)
    for (bn, sat), x in rekap_bahan.items():
        for k, (tgl, _) in x["drop"].items():
            if k in minggu and tgl not in semua_tgl:
                catatan.append(f"Bahan '{bn[:40]}' minggu {k} harus didatangkan {HARI[tgl.weekday()]} "
                               f"{tgl_indo(tgl)} — di luar periode laporan harian yang dibuat.")
    cache_ai, pakai_ai = {}, 0
    for k_mg, tanggal, per_hari in rencana_minggu:
        # satu minggu = satu sheet
        dst = wb_out.create_sheet(f"Harian M {ROMAWI[k_mg]}"[:31])
        lembar.append(dst)
        baris_tulis, pemisah = 1, []
        for t in tanggal:
            sel_hari = (dst.title, f"A{baris_tulis}")
            peta_b, peta_k = salin_blok(src, dst, list(range(r0, r0 + tinggi)), kolom, baris_tulis, 1, src_rumus=src)
            P = lambda dr, dc: (peta_b[r0 + dr], peta_k[c0 + dc])  # noqa: E731  (posisi relatif blok)
            hari_libur = t in libur
            hari_ini = [] if hari_libur else per_hari.get(t, [])
            kunci_t = t.strftime("%Y-%m-%d")
            timpa = HARIAN_TIMPA.get(kunci_t) if not hari_libur else None
            if timpa and timpa.get("pekerjaan") is not None:
                hari_ini = [(x[0], float(x[1] or 0), x[2] if len(x) > 2 else "", "") for x in timpa["pekerjaan"]
                            if x and x[0]]
            cuaca_t = (timpa or {}).get("cuaca") or "Cerah"
            # kop + tanda tangan (1) — nilai langsung, bukan rumus nama range
            for r, c, k in pos_kop:
                _tulis(dst, peta_b[r], peta_k[c], rumus_kop.get(k) or kop.get(k))
            for r, c, k in pos_ttd:
                _tulis(dst, peta_b[r], peta_k[c], rumus_kop.get(k) or kop.get(k))
            # hari & tanggal (bahasa Indonesia, teks)
            pos = _cari_label(src, r0, c0, "TANGGAL")
            if pos:
                _tulis(dst, peta_b[pos[0]], peta_k[pos[1] + 2], tgl_indo(t))
            pos = _cari_label(src, r0, c0, "HARI")
            if pos and txt(src.cell(*pos).value).upper() == "HARI":
                _tulis(dst, peta_b[pos[0]], peta_k[pos[1] + 2], HARI[t.weekday()])
            # cuaca statis (4)
            for r, c in pos_cuaca:
                _tulis(dst, peta_b[r], peta_k[c], cuaca_t)
            # pekerjaan hari ini (judul kelompok + item) & volume (2)
            for dr in range(10, 21):
                for dc in (12, 13, 14, 15):
                    _tulis(dst, *P(dr, dc), None)
            if hari_libur:
                baris_pk = [("Libur" + (f" – {libur[t]}" if libur[t] else ""), None, "", True)]
            elif not hari_ini:
                baris_pk = [("Tidak ada pekerjaan fisik", None, "", False)]
            else:  # nama item (+ lokasi bila pekerjaan yang sama ada di beberapa lokasi), tanpa judul kelompok
                baris_pk = [(nama, round(vol, 3), sat, False) for nama, vol, sat, kel in hari_ini]
            if len(baris_pk) > 11:
                baris_pk = baris_pk[:10] + [(f"… dan {len(baris_pk) - 10} baris lainnya", None, "", False)]
            for i, (nama, vol, sat, tebal) in enumerate(baris_pk):
                r_, c_ = P(10 + i, 12)
                isi_nama, isi_sat = nama, sat
                if link and vol is not None and nama in asal:  # link ke uraian & satuan di sheet Mingguan
                    sh_m, r_m, r_ind, akhir = asal[nama]
                    _sheet_bantu(wb_out, sh_m, wbv)
                    q = "'" + sh_m.replace("'", "''") + "'!"
                    uraian = (f'TRIM({q}$C${r_ind})&" - "&TRIM({q}$D${r_m})' if r_ind
                              else f'TRIM(IF(TRIM({q}$C${r_m})="",{q}$D${r_m},{q}$C${r_m}))')
                    akhir = akhir.replace('"', '""')
                    isi_nama = f"={uraian}" + (f'&"{akhir}"' if akhir else "")
                    isi_sat = f"={q}$I${r_m}&\"\""
                _tulis(dst, r_, c_, isi_nama)
                if tebal:
                    f0 = dst.cell(r_, c_).font
                    dst.cell(r_, c_).font = Font(name=f0.name, size=f0.size, color=f0.color, italic=f0.italic, bold=True)
                if vol is not None:
                    _tulis(dst, *P(10 + i, 13), vol if vol else " ")
                    _tulis(dst, *P(10 + i, 14), isi_sat)
                    lokasi.setdefault(basis.get(nama, nama), []).append((dst.title, dst.cell(r_, c_).coordinate, t))
            # tenaga = koefisien x volume hari itu (3)
            orang, tanpa = ar.tenaga_hari(hari_ini, ahsp_data)
            tanpa_koef |= tanpa
            if hari_ini:
                orang.setdefault("Pelaksana", 1)
                orang.setdefault("Petugas K3", 1)
            if timpa and timpa.get("tenaga") is not None:
                orang = {k: v for k, v in timpa["tenaga"].items() if v}
            # baris tenaga: Pelaksana, K3, Mandor, Kepala Tukang, 4 baris tukang, Pekerja. Tukang yang tidak ada
            # di template (mis. Tukang Las dari AHSP) menggantikan baris tukang bawaan yang hari itu nol.
            nama_t = [txt(src.cell(r0 + dr, c0 + 1).value) for dr in range(10, 19)]
            idx_tk = [i for i, n in enumerate(nama_t) if n.lower().startswith("tukang")]
            lain = [kk for kk in orang if kk.lower() not in {n.lower() for n in nama_t}]
            for kk in list(lain):
                bebas = next((i for i in idx_tk if not orang.get(nama_t[i])), None)
                if bebas is None:
                    break
                idx_tk.remove(bebas)
                nama_t[bebas] = kk
                lain.remove(kk)
            for i, nm_t in enumerate(nama_t):
                if not nm_t:
                    continue
                j = next((v for kk, v in orang.items() if kk.lower() == nm_t.lower()), 0)
                _tulis(dst, *P(10 + i, 1), nm_t)
                _tulis(dst, *P(10 + i, 3), j if j else None)  # tanpa angka 0
            # jumlah tenaga & APD (helm/rompi): jumlah 0 tampil spasi, bukan 0 / "-"
            pos = _cari_label(src, r0 + 10, c0, "JUMLAH", tinggi=13, lebar=3)
            if pos:
                a1, a2 = (dst.cell(P(10, 3)[0], P(10, 3)[1]).coordinate, dst.cell(*P(18, 3)).coordinate)
                _tulis(dst, peta_b[pos[0]], peta_k[pos[1] + 2], f'=IF(SUM({a1}:{a2})=0," ",SUM({a1}:{a2}))')
            pos = _cari_label(src, r0 + 20, c0, "HELM", tinggi=10, lebar=3)
            if pos:
                a1, a2 = (dst.cell(*P(13, 3)).coordinate, dst.cell(*P(18, 3)).coordinate)
                _tulis(dst, peta_b[pos[0]], peta_k[pos[1] + 2], f'=IF(SUM({a1}:{a2})=0," ",SUM({a1}:{a2}))')
            if lain:
                catatan.append((f"{tgl_indo(t)}: tenaga {', '.join(lain)} tidak muat di baris tenaga template.",)
                               + sel_hari)
            # material didatangkan hari ini (AHSP, H-1)
            for dr in range(10, 20):
                for dc in (5, 6, 7, 8):
                    _tulis(dst, *P(dr, dc), None)
            bahan = sorted(((bn, sat), jml) for (bn, sat), jml in (drop.get(t) or {}).items() if jml)
            if timpa and timpa.get("bahan") is not None:
                bahan = [((x[0], x[2] if len(x) > 2 else ""), float(x[1] or 0)) for x in timpa["bahan"] if x and x[0]]
            if len(bahan) > 10:
                catatan.append((f"{tgl_indo(t)}: {len(bahan)} jenis bahan didatangkan, hanya 10 muat di laporan: "
                                + ", ".join(b[0][0] for b in bahan[10:]),) + sel_hari)
            for i, ((bn, sat), jml) in enumerate(bahan[:10]):
                _tulis(dst, *P(10 + i, 5), bn)
                _tulis(dst, *P(10 + i, 6), round(jml, 2))
                if float(jml).is_integer():
                    dst.cell(*P(10 + i, 6)).number_format = "#,##0"
                _tulis(dst, *P(10 + i, 7), sat)
                _tulis(dst, *P(10 + i, 8), " ")  # jumlah ditolak: tanpa angka 0
            # alat sesuai pekerjaan hari ini (5)
            alat = ar.alat_hari(hari_ini, orang)
            if alat and ai is not None:
                kunci_ai = (tuple(sorted(n for n, *_ in hari_ini)), tuple(sorted(orang.items())))
                if kunci_ai not in cache_ai:
                    cache_ai[kunci_ai] = ar.alat_ai(ai, hari_ini, orang, alat)
                if cache_ai[kunci_ai]:
                    alat = cache_ai[kunci_ai]
                    pakai_ai += 1
            if timpa and timpa.get("alat") is not None:
                alat = [(x[0], x[1], x[2] if len(x) > 2 else "") for x in timpa["alat"] if x and x[0]]
            if HARIAN_REKAM is not None:
                HARIAN_REKAM[kunci_t] = {
                    "minggu": k_mg, "hari": HARI[t.weekday()],
                    "libur": (libur.get(t) or "libur") if hari_libur else "",
                    "pekerjaan": [[n, round(float(v or 0), 3), s] for n, v, s, *_ in hari_ini],
                    "tenaga": {k: v for k, v in orang.items() if v},
                    "bahan": [[bn, round(float(j), 2), s] for (bn, s), j in bahan],
                    "alat": [[an, j, s] for an, j, s in alat], "cuaca": cuaca_t}
            for dr in range(10, 20):
                for dc in (9, 10, 11):
                    _tulis(dst, *P(dr, dc), None)
            for i, (an, j, sat) in enumerate(alat[:10]):
                _tulis(dst, *P(10 + i, 9), an)
                _tulis(dst, *P(10 + i, 10), j if j else " ")
                if isinstance(j, (int, float)) and float(j).is_integer():
                    dst.cell(*P(10 + i, 10)).number_format = "#,##0"
                _tulis(dst, *P(10 + i, 11), sat)
            baris_tulis += tinggi
            pemisah.append(baris_tulis - 1)
            n_hari += 1
        atur_cetak(src, dst, baris_tulis - 1, lebar_blok, pemisah[:-1])
    if not n_hari:
        for sh in lembar:
            wb_out.remove(sh)
        return None
    if drop:
        catatan.append("Material: kebutuhan per minggu = volume Mingguan x koefisien analisa (sheet 'Breakdown "
                       "Analisa'); didrop H-1 sebelum hari pertama dipakai (bukan hari Minggu / libur) hanya bila stok "
                       "kurang; pasir / split / kerikil / batu per truk 8 m3, bahan lain per satuan beli, dibulatkan ke "
                       "atas, sisa jadi stok minggu berikutnya. Satuan beli: semen sak 50 kg; pasir m3 (1.400 kg/m3); "
                       "split/kerikil m3 (1.350 kg/m3); baja ringan & besi hollow batang 6 m; kalsiplank/lisplank "
                       "lembar 3 m; pipa PVC batang 4 m; besi beton batang 12 m (berat 0,006165 x d^2 kg/m); gypsum "
                       "lembar 1,2 x 2,4 m; multiplek 1,22 x 2,44 m; kabel roll 50 m; cat galon 5 kg; keramik per "
                       "dus (40x40 isi 6, 60x60 isi 4); bata ringan m3 (60x20 cm); air tidak dicatat.")
    if tanpa_koef:
        catatan.append(f"{len(tanpa_koef)} item tanpa koefisien tenaga (dipakai minimum 1 tukang + 1 pekerja): "
                       + "; ".join(sorted(tanpa_koef)[:6]) + (" …" if len(tanpa_koef) > 6 else ""))
    if ai is not None:
        catatan.append(f"Alat: AI lokal dipakai untuk {pakai_ai} hari; hari lain memakai aturan bawaan."
                       if pakai_ai else "Alat: AI lokal tidak menjawab/ditolak validasi — memakai aturan bawaan.")
    return lembar[0]



# ----------------------------------------------------------------- AHSP: telusur item -> analisa, sheet noted
AHSP_BAWAAN = os.path.join(bl.SKILL_DIR, "template", "ahsp_ck_2025.json")
_CACHE_AHSP = {}


def siapkan_ahsp(wbv, d, ahsp_path=None):
    """Koefisien per item: AHSP pengguna (format sederhana, menimpa) -> analisa AHSP CK yang ditelusuri.
    Kembalikan (resolver {nama: entri}, telusur {nama: hasil}, keterangan sumber)."""
    import ahsp as ah
    import ahsp_ck as ck
    items, seen = [], set()
    for _, (it, _) in d["mingguan_item"].items():
        for x in it:
            if x["nama"] not in seen:
                seen.add(x["nama"])
                items.append(x)
    import analisa_sheet as an
    sederhana, data, ren = {}, None, None
    sumber = "AHSP Cipta Karya SE Bina Konstruksi No. 30/2025 (bawaan aplikasi)"
    if ahsp_path and os.path.exists(ahsp_path):
        if ck.adalah_workbook_ck(ahsp_path):
            data = _CACHE_AHSP.get(ahsp_path) or ck.muat(ahsp_path)
            _CACHE_AHSP[ahsp_path] = data
            sumber = f"AHSP pengguna (format Cipta Karya): {os.path.basename(ahsp_path)}"
        else:
            # RAB PERENCANAAN: item Mingguan dicocokkan per baris -> rujukan harga satuan -> sheet analisa
            ren = an.peta_perencanaan(items, ahsp_path)
            if ren is not None:
                sumber = (f"RAB perencanaan {os.path.basename(ahsp_path)} (item dicocokkan per baris, analisa dari "
                          "rujukan harga satuan); item yang tidak terpasang: AHSP bawaan (tebakan)")
            else:
                sederhana = ah.baca(ahsp_path)
                sumber += f" + AHSP pengguna {os.path.basename(ahsp_path)} (menimpa item yang cocok)"
    if data is None:
        data = _CACHE_AHSP.get(AHSP_BAWAAN) or ck.muat(AHSP_BAWAAN)
        _CACHE_AHSP[AHSP_BAWAAN] = data
    tel = ck.telusur_paket(wbv, items, data, sumber)
    resolver = {}
    for nama, t in tel.items():
        e = ah.cocok(nama, sederhana) if sederhana else None
        if ren and nama in ren and not ck.NON_FISIK.search(nama):
            a, ket = ren[nama]
            tg = {}
            for n, _, kf in a.get("tenaga") or []:
                tg[ck.nama_tenaga(n)] = tg.get(ck.nama_tenaga(n), 0.0) + kf
            resolver[nama] = {"tenaga": tg, "bahan": list(a.get("bahan") or []), "alat": list(a.get("alat") or []),
                              "asal": ket}
            t.update(kode=a.get("kode") or "", uraian=_t_(a.get("uraian")), status="Cocok (RAB perencanaan)",
                     dipakai=True, tenaga=tg, bahan=list(a.get("bahan") or []), alat=list(a.get("alat") or []))
            t["catatan"].insert(0, ket)
            t["pakai"] = f"RAB perencanaan: analisa {a.get('kode') or ''}"
        elif e and (e["tenaga"] or e["bahan"] or e["alat"]):
            resolver[nama] = {"tenaga": dict(e["tenaga"]), "bahan": list(e["bahan"]),
                              "alat": [(n, "", k) for n, k in e["alat"]], "asal": "AHSP pengguna"}
            t["catatan"].insert(0, f"Dipakai AHSP pengguna (kata kunci '{e['kunci']}'), menimpa analisa bawaan.")
            t["pakai"] = "AHSP pengguna"
        elif t["dipakai"]:
            asal = "AHSP file pengguna" if sumber.startswith("AHSP pengguna (format") else "AHSP bawaan"
            resolver[nama] = {"tenaga": t["tenaga"], "bahan": t["bahan"], "alat": t["alat"],
                              "asal": f"{asal} (tebakan nama + satuan + harga): {t['kode']} "
                                      f"{_t_(t.get('uraian'))[:60]}"}
            t["pakai"] = f"Analisa {t['kode']} (tebakan)"
        else:
            t["pakai"] = "Minimum (1 tukang + 1 pekerja)" if t["status"] != "Non-fisik" else "-"
    return resolver, tel, sumber


def _t_(v):
    return " ".join(str(v).split()) if v is not None else ""


def buat_noted(wb, label, tel, catatan, sumber, path_xlsx, lokasi=None):
    """Sheet 'noted': hasil penelusuran item -> analisa AHSP, analisa yang tidak ditemukan, dan keanehan.
    Kolom 'Lihat di laporan' = link ke sel item di sheet harian (hari pertama item dikerjakan)."""
    lokasi = lokasi or {}
    biru = Font(color="0563C1", underline="single")

    def link(sel, sheet, koord, teks):
        from openpyxl.worksheet.hyperlink import Hyperlink
        sel.value = teks
        sel.hyperlink = Hyperlink(ref=sel.coordinate, location=f"'{sheet}'!{koord}", tooltip="Buka di laporan harian")
        sel.font = biru
    from openpyxl.styles import Alignment, Border, PatternFill, Side
    if "noted" in wb.sheetnames:
        wb.remove(wb["noted"])
    ws = wb.create_sheet("noted")
    tebal = Font(bold=True)
    ws["A1"] = f"CATATAN PENELUSURAN AHSP — {label}"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = f"Sumber analisa: {sumber}"
    ws["A3"] = f"Laporan fisik: {os.path.basename(path_xlsx)}   ·   dibuat {dt.datetime.now():%d-%m-%Y %H:%M}"
    ws["A4"] = ("Penelusuran: nama item dicocokkan dengan uraian analisa (kata kunci, satuan, spesifikasi mutu/"
                "campuran/ukuran) dan harga satuan RAB dibandingkan dengan HSP analisa.")
    hit = {}
    for t in tel.values():
        hit[t["status"]] = hit.get(t["status"], 0) + 1
    ws["A5"] = "Ringkasan: " + ", ".join(f"{k} {v}" for k, v in sorted(hit.items()))
    kepala = ["No", "Uraian item (laporan fisik)", "Lihat di laporan", "Sat", "Volume", "Harga satuan RAB",
              "Kode analisa", "Uraian analisa AHSP", "Sat analisa", "HSP analisa", "Status", "Dipakai untuk hitung",
              "Catatan"]
    r0 = 7
    for c, h in enumerate(kepala, 1):
        x = ws.cell(r0, c, h)
        x.font, x.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F3864")
        x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    warna = {"Cocok": "E2EFDA", "Cocok (harga)": "FFF2CC", "Perlu dicek": "FFF2CC", "Ikut item lain": "FFF2CC",
             "Tidak ditemukan": "F8CBAD", "Non-fisik": "EDEDED"}
    garis = Side(style="thin", color="BFBFBF")
    urut = {"Tidak ditemukan": 0, "Perlu dicek": 1, "Cocok (harga)": 2, "Ikut item lain": 3, "Non-fisik": 5}
    r = r0
    for i, t in enumerate(sorted(tel.values(), key=lambda x: urut.get(x["status"], 4)), 1):
        r += 1
        nilai = [i, t["nama"], None, t["satuan"], t["volume"], t["harga_rab"], t["kode"], t["uraian"],
                 t["sat_analisa"], t["hsp"], t["status"], t.get("pakai", ""), "\n".join("• " + c for c in t["catatan"])]
        for c, v in enumerate(nilai, 1):
            x = ws.cell(r, c, v)
            x.alignment = Alignment(vertical="top", wrap_text=c in (2, 3, 8, 12, 13))
            x.border = Border(left=garis, right=garis, top=garis, bottom=garis)
            if c in (6, 10):
                x.number_format = "#,##0"
        ws.cell(r, 11).fill = PatternFill("solid", fgColor=warna.get(t["status"], "FFFFFF"))
        lok = lokasi.get(t["nama"])
        if lok:
            sh, koord, tg = lok[0]
            teks = f"{sh}, {tg.day:02d}/{tg.month:02d}" + (f" (+{len(lok) - 1} hari)" if len(lok) > 1 else "")
            link(ws.cell(r, 3), sh, koord, teks)
            link(ws.cell(r, 2), sh, koord, t["nama"])
        else:
            ws.cell(r, 3, "tidak dikerjakan di periode ini").font = Font(italic=True, color="808080")
    r += 2
    ws.cell(r, 1, "Catatan lain dari proses generate").font = tebal
    for c in dict.fromkeys(catatan):
        r += 1
        teks = c[0] if isinstance(c, tuple) else c
        x = ws.cell(r, 2, "• " + teks)
        x.alignment = Alignment(wrap_text=True, vertical="top")
        if isinstance(c, tuple):  # catatan per hari -> link ke blok hari itu
            link(x, c[1], c[2], "• " + teks)
        else:
            nama = next((n for n in lokasi if f"'{n[:40]}'" in teks), None)
            if nama:
                link(x, lokasi[nama][0][0], lokasi[nama][0][1], "• " + teks)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=13)
        ws.row_dimensions[r].height = 15 * (1 + len(teks) // 160)
    for kol, lb in zip("ABCDEFGHIJKLM", (5, 44, 18, 6, 9, 13, 12, 44, 8, 13, 14, 20, 70)):
        ws.column_dimensions[kol].width = lb
    ws.freeze_panes = ws.cell(r0 + 1, 3)
    ws.sheet_view.zoomScale = 85
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    return ws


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


def rencana_harian(path_xlsx, minggu_spec="semua", libur=None, ahsp_path=None):
    """Rencana Laporan Harian tiap tanggal (pekerjaan + volume, tenaga, bahan, alat, cuaca) dari file laporan fisik,
    dihitung seperti --generate harian tetapi tanpa menyimpan workbook. -> {"YYYY-MM-DD": {...}}"""
    global HARIAN_REKAM
    d = lf.muat(path_xlsx)
    d["_path"] = path_xlsx
    wbv = d["_wb"]
    n_real = len(d["real"])
    resolver, _, _ = siapkan_ahsp(wbv, d, ahsp_path)
    tersedia_m = sorted(sheet_periode(wbv, "MINGGUAN", "MINGGU"))
    mg = bl.pilih_periode(minggu_spec, [k for k in tersedia_m if k <= n_real] or tersedia_m)
    HARIAN_REKAM = {}
    try:
        gen_harian(wbv, d, openpyxl.Workbook(), mg, libur or {}, None, resolver, [], None, {})
        return dict(HARIAN_REKAM)
    finally:
        HARIAN_REKAM = None


# ----------------------------------------------------------------- utama
def generate(path_xlsx, label, jenis, minggu_spec="terakhir", bulan_spec="terakhir", gabung=True, pdf=True,
             libur=None, out_dir=".", ahsp_path=None, ai=None, link=False):
    """jenis: subset dari ['harian','mingguan','bulanan','kurva']. Kembalikan daftar file hasil.
    link=True: hasil akan digabung ke file laporan itu sendiri (harian: rumus link ke Database & Mingguan)."""
    d = lf.muat(path_xlsx)
    d["_path"] = path_xlsx
    wbv = d["_wb"]
    n_real = len(d["real"])
    resolver, tel, sumber_ahsp = (siapkan_ahsp(wbv, d, ahsp_path) if "harian" in jenis else ({}, {}, ""))
    catatan = []
    tersedia_m = sorted(sheet_periode(wbv, "MINGGUAN", "MINGGU"))
    tersedia_b = sorted(sheet_periode(wbv, "BULANAN", "BULAN"))
    mg = bl.pilih_periode(minggu_spec, [k for k in tersedia_m if k <= n_real] or tersedia_m)
    bg = bl.pilih_periode(bulan_spec, tersedia_b)
    tmp = tempfile.mkdtemp(prefix="gen_fisik_")
    rencana = []  # (kunci, judul sheet, fungsi pembuat)

    def _harian_noted(wb, j):
        lokasi = {}
        sh = gen_harian(wbv, d, wb, mg, libur, j, resolver, catatan, ai, lokasi, link=link)
        if sh is not None:
            buat_noted(wb, label, tel, catatan, sumber_ahsp, path_xlsx, lokasi)
        return sh
    if "harian" in jenis:
        if mg:
            rencana.append(("harian", f"Harian {bl.teks_periode(mg)}".replace("ke-", "M "),
                            lambda wb, j: _harian_noted(wb, j)))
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
        print(f"  {os.path.basename(p)}: {', '.join(w.title for w in wb.worksheets if w.sheet_state == 'visible')}")
        if pdf:
            pp = ke_pdf(p)
            if pp:
                hasil.append(pp)
                print(f"Selesai: {pp}")

    per = (f"minggu {bl.teks_periode(mg)}" if mg else "") + (f", bulan {bl.teks_periode(bg)}" if bg and "bulanan" in jenis else "")
    if gabung and len({k for k, _, _ in rencana}) > 1:
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        for kunci, judul, fn in rencana:
            if fn(wb, judul) is None:
                print(f"  * {label}: {judul} tidak dibuat (template/data tidak ditemukan).")
        simpan(wb, f"Laporan Fisik {per.strip(', ')} {label}".replace("  ", " ").strip())
    else:
        nama_jenis = {"harian": "Harian", "mingguan": "Mingguan", "bulanan": "Bulanan", "kurva": "TS"}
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
            simpan(wb, f"{nama_jenis[kunci]} {per_j} {label}".replace("  ", " ").strip())
    shutil.rmtree(tmp, ignore_errors=True)
    for c in dict.fromkeys(catatan):
        print(f"  * {label}: {c[0] if isinstance(c, tuple) else c}")
    return hasil
