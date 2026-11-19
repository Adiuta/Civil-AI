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
    # urutkan: urutan baris laporan, tetapi di dalam satu elemen beton: besi -> bekisting -> beton
    def kunci(x):
        urut, nama = x[0], x[1]
        induk = nama.split(" - ", 1)[0] if " - " in nama else None
        return (min(p[0] for p in pekerjaan if induk and p[1].startswith(induk + " - ")) if induk else urut,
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


def gen_harian(wbv, d, wb_out, minggu, libur=None, judul_sheet=None, ahsp_data=None, catatan=None):
    """Satu sheet berisi laporan harian semua tanggal pada minggu-minggu terpilih (1 halaman per hari).
    Pekerjaan dijadwalkan berurutan; tenaga & bahan dari AHSP (bila ada); alat sesuai pekerjaan hari itu."""
    import ahsp as ah
    ahsp_data = ahsp_data or {}
    libur = libur or {}
    catatan = catatan if catatan is not None else []
    nm_h = next((n for n in wbv.sheetnames if n.strip().upper() == "HARIAN"), None)
    dari_bawaan = not nm_h
    if nm_h:
        src = wbv[nm_h]
        src_rumus = None
        if d.get("_path"):
            try:
                src_rumus = openpyxl.load_workbook(d["_path"], data_only=False)[nm_h]
            except Exception:
                src_rumus = None
    else:
        # laporan fisik tanpa sheet Harian -> pakai template harian bawaan aplikasi
        if not os.path.exists(TEMPLATE_HARIAN):
            return None
        src = src_rumus = openpyxl.load_workbook(TEMPLATE_HARIAN)["Harian"]
        catatan.append("Sheet 'Harian' tidak ada di laporan fisik: dipakai template harian bawaan aplikasi; "
                       "kop & tanda tangan diisi dari sheet Database.")
    idx = indeks_harian(src)
    if not idx:
        return None
    tgl_urut = sorted(idx)
    nama_kel = {g["no"]: g["nama"].strip() for g in d["ts"]}
    # progres per item per minggu
    item_minggu = {}
    for nm, (it, _) in d["mingguan_item"].items():
        for x in it:
            for k, m in x["minggu"].items():
                v = lf.angka(m["ini"])
                if v and v > 0:
                    vol = lf.angka(x["volume"]) or 0
                    bobot_mg = (v / vol * x["bobot"]) if vol else 0.0
                    item_minggu.setdefault(k, {})[x["nama"]] = (x["baris"], x["nama"], v, x["satuan"], bobot_mg,
                                                                x["kelompok"])
    dst = wb_out.create_sheet((judul_sheet or "Harian")[:31])
    baris_tulis, pemisah, lebar_blok, n_hari = 1, [], 0, 0
    tanpa_ahsp = set()
    rencana_minggu, drop, semua_tgl = [], {}, set()
    for k in minggu:
        if k > len(d["minggu"]):
            continue
        w = d["minggu"][k - 1]
        tanggal = [dt.datetime(t.year, t.month, t.day) for t in
                   (w["mulai"] + dt.timedelta(days=i) for i in range((w["sampai"] - w["mulai"]).days + 1))]
        kerja = [t for t in tanggal if t not in libur]  # semua hari kerja, kecuali tanggal libur
        pekerjaan = sorted((item_minggu.get(k) or {}).values())
        per_hari, mulai = jadwal_minggu(pekerjaan, kerja)
        rencana_minggu.append((tanggal, per_hari))
        semua_tgl.update(tanggal)
        # bahan didatangkan H-1 sebelum item mulai (bukan hari Minggu)
        for nama, h_mulai in mulai.items():
            e = ah.cocok(nama, ahsp_data)
            if not e:
                tanpa_ahsp.add(nama)
                continue
            vol = next(p[2] for p in pekerjaan if p[1] == nama)
            hd = hari_drop(h_mulai, libur)
            for bn, sat, koef in e["bahan"]:
                drop.setdefault(hd, {}).setdefault((bn, sat), 0.0)
                drop[hd][(bn, sat)] += vol * koef
            if e["bahan"]:
                drop.setdefault(hd, {}).setdefault(("_untuk", ""), []).append((nama, h_mulai))
    for hd, isi in sorted(drop.items()):
        if hd not in semua_tgl:
            for nama, h_mulai in isi.get(("_untuk", ""), []):
                catatan.append(f"Bahan '{nama[:40]}' (mulai {HARI[h_mulai.weekday()]} {tgl_indo(h_mulai)}) harus "
                               f"didatangkan {HARI[hd.weekday()]} {tgl_indo(hd)} — di luar periode yang dibuat.")
    for tanggal, per_hari in rencana_minggu:
        for t in tanggal:
                dasar = max((x for x in tgl_urut if x <= t), default=tgl_urut[0])
                r0, c0 = idx[dasar]
                tinggi = 42
                kolom = list(range(c0 - 1, c0 + 16))
                peta_b, peta_k = salin_blok(src, dst, list(range(r0, r0 + tinggi)), kolom, baris_tulis, 1,
                                            src_rumus=src_rumus)
                lebar_blok = len(kolom)
                P = lambda dr, dc: (peta_b[r0 + dr], peta_k[c0 + dc])  # noqa: E731  (posisi relatif blok)
                if dari_bawaan:  # =pekerjaan, =lokasi, ... -> nilai dari Database paket ini
                    for r_ in range(r0, r0 + tinggi):
                        for c_ in kolom:
                            f = src.cell(r_, c_).value
                            if (isinstance(f, str) and re.fullmatch(r"=[A-Za-z_][A-Za-z0-9_]*", f)
                                    and not re.fullmatch(r"=[A-Za-z]{1,3}\d+", f)):  # =N8 = sel, bukan nama
                                _tulis(dst, peta_b[r_], peta_k[c_], nilai_nama(wbv, f[1:]))
                hari_libur = t in libur
                hari_ini = per_hari.get(t, [])
                # --- hari & tanggal (bahasa Indonesia, teks)
                pos = _cari_label(src, r0, c0, "TANGGAL")
                if pos:
                    _tulis(dst, peta_b[pos[0]], peta_k[pos[1] + 2], tgl_indo(t))
                pos = _cari_label(src, r0, c0, "HARI")
                if pos and txt(src.cell(*pos).value).upper() == "HARI":
                    _tulis(dst, peta_b[pos[0]], peta_k[pos[1] + 2], HARI[t.weekday()])
                # --- pekerjaan hari ini (judul kelompok + item) & volume
                for dr in range(10, 21):
                    for dc in (12, 13, 14, 15):
                        _tulis(dst, *P(dr, dc), None)
                if hari_libur:
                    baris_pk = [("Libur" + (f" – {libur[t]}" if libur[t] else ""), None, "", True)]
                elif not hari_ini:
                    baris_pk = [("Tidak ada pekerjaan fisik", None, "", False)]
                else:
                    baris_pk, kel_lalu = [], None
                    for nama, vol, sat, kel in hari_ini:
                        if kel and kel != kel_lalu and kel in nama_kel:
                            baris_pk.append((nama_kel[kel], None, "", True))
                            kel_lalu = kel
                        baris_pk.append((nama, round(vol, 3), sat, False))
                if len(baris_pk) > 11:
                    baris_pk = baris_pk[:10] + [(f"… dan {len(baris_pk) - 10} baris lainnya", None, "", False)]
                for i, (nama, vol, sat, tebal) in enumerate(baris_pk):
                    r_, c_ = P(10 + i, 12)
                    _tulis(dst, r_, c_, nama)
                    if tebal:
                        f0 = dst.cell(r_, c_).font
                        dst.cell(r_, c_).font = Font(name=f0.name, size=f0.size, color=f0.color, italic=f0.italic, bold=True)
                    if vol is not None:
                        _tulis(dst, *P(10 + i, 13), vol)
                        _tulis(dst, *P(10 + i, 14), sat)
                # --- tenaga kerja dari AHSP (Pelaksana & K3 tetap dari template; libur = 0)
                tenaga = {}
                for nama, vol, sat, kel in hari_ini:
                    e = ah.cocok(nama, ahsp_data)
                    if e:
                        for tn, koef in e["tenaga"].items():
                            tenaga[tn.lower()] = tenaga.get(tn.lower(), 0) + koef * vol
                baris_t = [(dr, txt(src.cell(r0 + dr, c0 + 1).value).lower()) for dr in range(10, 19)]
                baris_t = [(dr, n) for dr, n in baris_t if n]
                jenis_hari = []
                if not tenaga and hari_ini:
                    for nama, *_ in hari_ini:
                        n = nama.lower()
                        j = next((tk for kunci_p, tk in TUKANG_PEKERJAAN if any(kk in n for kk in kunci_p)), None)
                        if j and j not in jenis_hari:
                            jenis_hari.append(j)
                tukang_asli = sum(src.cell(r0 + dr, c0 + 3).value or 0 for dr, n in baris_t
                                  if n.startswith("tukang") and isinstance(src.cell(r0 + dr, c0 + 3).value, (int, float)))
                for i_t, (dr, nm_t) in enumerate(baris_t):
                    if hari_libur:
                        _tulis(dst, *P(dr, 3), 0)
                    elif tenaga and not nm_t.startswith(("pelaksana", "petugas")):
                        oh = next((v for kk, v in tenaga.items() if kk in nm_t or nm_t in kk), 0)
                        _tulis(dst, *P(dr, 3), int(-(-oh // 1)) if oh > 1e-9 else 0)
                    elif jenis_hari and nm_t.startswith("tukang") and tukang_asli:
                        if nm_t in jenis_hari:
                            bagi, sisa = divmod(int(tukang_asli), len(jenis_hari))
                            _tulis(dst, *P(dr, 3), max(bagi + (1 if jenis_hari.index(nm_t) < sisa else 0), 1))
                        else:
                            _tulis(dst, *P(dr, 3), 0)
                # --- material didatangkan hari ini (dari AHSP, H-1)
                bahan = sorted(x for x in (drop.get(t) or {}).items() if x[0][0] != "_untuk")
                if True:  # kolom bahan selalu mengikuti jadwal baru (kosong bila AHSP belum diisi)
                    for dr in range(10, 20):
                        for dc in (5, 6, 7, 8):
                            _tulis(dst, *P(dr, dc), None)
                    for i, ((bn, sat), jml) in enumerate(bahan[:10]):
                        _tulis(dst, *P(10 + i, 5), bn)
                        _tulis(dst, *P(10 + i, 6), round(jml, 2))
                        _tulis(dst, *P(10 + i, 7), sat)
                        _tulis(dst, *P(10 + i, 8), 0)
                # --- alat sesuai pekerjaan hari ini
                perlu = set()
                alat_ahsp = {}
                for nama, vol, sat, kel in hari_ini:
                    e = ah.cocok(nama, ahsp_data)
                    if e and e["alat"]:
                        for an, j in e["alat"]:
                            alat_ahsp[an.lower()] = max(alat_ahsp.get(an.lower(), 0), j)
                    else:
                        n = nama.lower()
                        for kunci_p, kunci_a in ALAT_PEKERJAAN:
                            if any(kk in n for kk in kunci_p):
                                perlu.update(kunci_a)
                dipakai_ahsp = set()
                kosong_a = []
                for dr in range(10, 20):
                    nm_a = txt(src.cell(r0 + dr, c0 + 9).value).lower()
                    if not nm_a:
                        kosong_a.append(dr)
                        continue
                    if hari_libur or not hari_ini:
                        j = 0
                    elif any(kk in nm_a or nm_a in kk for kk in alat_ahsp):
                        kk_ = next(kk for kk in alat_ahsp if kk in nm_a or nm_a in kk)
                        j = alat_ahsp[kk_]
                        dipakai_ahsp.add(kk_)
                    elif any(kk in nm_a for kk in perlu) or any(kk in nm_a for kk in SELALU_ALAT):
                        asli = src.cell(r0 + dr, c0 + 10).value
                        j = asli if isinstance(asli, (int, float)) and asli > 0 else 1
                    else:
                        j = 0
                    _tulis(dst, *P(dr, 10), j)
                    if not j:
                        kosong_a.append(dr)
                sisa_alat = [(kk, v) for kk, v in alat_ahsp.items() if kk not in dipakai_ahsp]
                for dr, (kk, v) in zip(sorted(kosong_a), sisa_alat):
                    _tulis(dst, *P(dr, 9), kk.title())
                    _tulis(dst, *P(dr, 10), v)
                    _tulis(dst, *P(dr, 11), "Bh")
                baris_tulis += tinggi
                pemisah.append(baris_tulis - 1)
                n_hari += 1
    if not n_hari:
        wb_out.remove(dst)
        return None
    if not ahsp_data:
        catatan.append("AHSP belum diisi: kolom bahan dikosongkan; jumlah tukang dari data harian asli dibagi ke "
                       "jenis tukang sesuai pekerjaan hari itu. Buat & isi file AHSP agar tenaga dan bahan "
                       "(drop H-1) dihitung.")
    elif tanpa_ahsp:
        catatan.append(f"{len(tanpa_ahsp)} item belum ada di AHSP (tenaga/bahan item itu tidak dihitung): "
                       + "; ".join(sorted(tanpa_ahsp)[:5]) + (" …" if len(tanpa_ahsp) > 5 else ""))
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
             libur=None, out_dir=".", ahsp_path=None):
    """jenis: subset dari ['harian','mingguan','bulanan','kurva']. Kembalikan daftar file hasil."""
    import ahsp as ah
    d = lf.muat(path_xlsx)
    d["_path"] = path_xlsx
    wbv = d["_wb"]
    n_real = len(d["real"])
    ahsp_data = ah.baca(ahsp_path)
    catatan = []
    tersedia_m = sorted(sheet_periode(wbv, "MINGGUAN", "MINGGU"))
    tersedia_b = sorted(sheet_periode(wbv, "BULANAN", "BULAN"))
    mg = bl.pilih_periode(minggu_spec, [k for k in tersedia_m if k <= n_real] or tersedia_m)
    bg = bl.pilih_periode(bulan_spec, tersedia_b)
    tmp = tempfile.mkdtemp(prefix="gen_fisik_")
    rencana = []  # (kunci, judul sheet, fungsi pembuat)
    if "harian" in jenis:
        if mg:
            rencana.append(("harian", f"Harian {bl.teks_periode(mg)}".replace("ke-", "M "),
                            lambda wb, j: gen_harian(wbv, d, wb, mg, libur, j, ahsp_data, catatan)))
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
    for c in dict.fromkeys(catatan):
        print(f"  * {label}: {c}")
    return hasil
