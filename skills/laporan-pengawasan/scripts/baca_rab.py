#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Baca file RAB (RAB kontraktor yang berisi sheet analisa sendiri, RAB biasa, atau sheet RAB laporan fisik) dan
SCAN apakah tiap item sudah punya analisa harga satuan.

Status analisa per item:
  "analisa"      harga satuan merujuk sheet REKAP ANALISA / sheet analisa di file yang sama (atau mengikuti sel
                 harga item lain yang merujuk analisa)  -> kode & uraian analisa diambil dari sheet rekap
  "ahsp"         tidak ada sheet analisa di file, tetapi item tertelusur ke AHSP Cipta Karya bawaan (nama+harga)
  "tanpa"        harga diketik langsung / tidak tertelusur  -> PERINGATAN KUNING
  "rusak"        rujukan analisa #REF! / sheet tidak ada     -> PERINGATAN KUNING

Pemakaian CLI:  python baca_rab.py RAB.xlsx [--laporan CEK_RAB.xlsx]
"""
import os
import re
import sys

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

RE_REF = re.compile(r"^=\s*\+?\s*(?:'([^']+)'|([A-Za-z0-9_\. ]+))?!?\$?([A-Z]{1,3})\$?(\d+)\s*$")
RE_SELREF = re.compile(r"^=\s*\+?\s*(?:(?:'([^']+)'|([A-Za-z0-9_\.]+))!)?\$?([A-Z]{1,3})\$?(\d+)\s*$")
KUNING = "FFF2CC"


def _t(v):
    return " ".join(str(v).split()) if v is not None else ""


def _num(v):
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def cari_sheet_rab(wb, awalan=("RAB",)):
    """Sheet RAB utama: nama diawali 'RAB' (bukan REKAP/BACKUP), terlihat, punya kepala VOLUME/SAT/HARGA.
    awalan lain mis. ('MC O', 'MC-0') untuk mencari sheet MC-0."""
    calon = []
    for ws in wb.worksheets:
        nm = ws.title.strip().upper()
        if not nm.startswith(tuple(a.upper() for a in awalan)) or ws.sheet_state != "visible":
            continue
        kepala = _kepala(ws)
        if kepala:
            calon.append((ws, kepala))
    if not calon:  # tidak ada sheet bernama RAB...: sheet terlihat pertama yang punya tabel RAB
        for ws in wb.worksheets:
            if ws.sheet_state == "visible" and not ws.title.strip().upper().startswith(("REKAP", "BACKUP")):
                kepala = _kepala(ws)
                if kepala:
                    return ws, kepala
    return calon[0] if calon else (None, None)


KATA_JUDUL = re.compile(r"^(NO\.?|NOMOR|N0|URAIAN|PEKERJAAN|JENIS|ITEM|SAT\.?|SATUAN|VOL\.?|VOLUME|HARGA|JUMLAH|JML\.?|"
                        r"RP\.?|\(?RP\.?\)?|KET\.?|KETERANGAN|KODE|ANALISA|BOBOT|%|=|X|DAN|TOTAL|"
                        # lampiran BA klarifikasi/negosiasi: beberapa kelompok harga + kolom pajak per item
                        r"PAJAK|PPN|SBLM|SEBELUM|SESUDAH|STLH|SETELAH|TERMASUK|TMSK|INCL|EXCL|TANPA|HRG|SATUA|"
                        r"HPS|OE|PENAWARAN|TERKOREKSI|KOREKSI|NEGOSIASI|NEGO|KLARIFIKASI|HASIL|KONTRAK|KESEPAKATAN|"
                        r"KUANTITAS|QTY|NILAI|PRICE|UNIT|AMOUNT|DESKRIPSI|DESCRIPTION|"
                        # MC-0 / MC-100: KONTRAK | MC.O | PERHITUNGAN TAMBAH KURANG, JMLH HARGA
                        r"MC|MC\.?[O0]|MC\.?100|PERHITUNGAN|TAMBAH|KURANG|JMLH|RENCANA|ADDENDUM|CCO|AKHIR|AWAL|"
                        r"\(|\)|[A-Z]|\d{1,3}([.,]\d+)?%?)$")


def _baris_judul(ws, r, kolom):
    """True bila semua isi baris r berupa kata judul tabel / kode kolom (a b c, 1 2 3, 'Rp.', 'f = d x e')."""
    if r < 1:
        return None  # di atas baris pertama: anggap kosong
    isi = [ws.cell(r, c).value for c in kolom]
    isi = [v for v in isi if v not in (None, "")]
    if not isi:
        return None  # baris kosong: netral
    for v in isi:
        if isinstance(v, (int, float)):
            if not 0 <= v <= 100:  # kode kolom 1 2 3 ... / tarif pajak 0,11 / 11
                return False
            continue
        kata = re.split(r"[\s/\-,:]+", _t(v).upper().replace("(", " ( ").replace(")", " ) "))
        if not all(KATA_JUDUL.match(w) or re.fullmatch(r"[A-Z]?=?[A-Z]?", w) for w in kata if w):
            return False
    return True


def _kode_kolom(ws, r, kolom):
    """Baris kode kolom: a b c ... / 1 2 3 ... / 'f = d x e'."""
    isi = [ws.cell(r, c).value for c in kolom if ws.cell(r, c).value not in (None, "")]
    return bool(isi) and all(isinstance(v, int) or re.fullmatch(r"[a-zA-Z]|\d{1,2}|.*=.*", _t(v)) for v in isi)


def baris_tersembunyi(ws, r):
    """Baris yang di-hide di Excel (termasuk grup/outline yang dilipat): diabaikan saat impor RAB."""
    d = ws.row_dimensions.get(r) if hasattr(ws.row_dimensions, "get") else None
    return bool(d is not None and d.hidden)


def kolom_tersembunyi(ws, c):
    """Kolom yang di-hide (lebar kolom tersimpan per rentang min..max): diabaikan saat impor RAB."""
    from openpyxl.utils import get_column_letter
    for d in ws.column_dimensions.values():
        if d.min and d.max and d.min <= c <= d.max:
            return bool(d.hidden)
    d = ws.column_dimensions.get(get_column_letter(c)) if hasattr(ws.column_dimensions, "get") else None
    return bool(d is not None and d.hidden)


def _kepala(ws):
    """Kenali tabel RAB di posisi mana pun: cari baris yang memuat 'VOLUME', ambil pita baris judul di sekitarnya
    (judul 1-3 tingkat, sel gabungan), gabungkan teks judul per kolom lalu kenali kolomnya dari teks gabungan:
    NO, URAIAN/PEKERJAAN, SAT/SATUAN, VOLUME, HARGA (SATUAN), JUMLAH (HARGA).
    Kembalikan {'baris' (baris terakhir sebelum data), 'baris_kepala', 'no', 'uraian', 'sat', 'vol', 'harga',
    'jumlah'}."""
    maks_c = min(ws.max_column, 40)
    kolom = [c for c in range(1, maks_c + 1) if not kolom_tersembunyi(ws, c)]  # kolom di-hide diabaikan
    for r in range(1, min(ws.max_row, 60) + 1):
        if not any("VOLUME" in _t(ws.cell(r, c).value).upper() or _t(ws.cell(r, c).value).upper() in ("VOL", "VOL.")
                   for c in kolom):
            continue
        # pita judul: naik/turun selama barisnya berisi kata judul (baris kosong boleh di tengah)
        atas = r
        while atas > 1 and _baris_judul(ws, atas - 1, kolom) is not False and r - atas < 3:
            if _baris_judul(ws, atas - 1, kolom) is None and _baris_judul(ws, atas - 2, kolom) is not True:
                break
            atas -= 1
        bawah = r
        while bawah < ws.max_row and _baris_judul(ws, bawah + 1, kolom) is not False and bawah - r < 4:
            bawah += 1
        while bawah > r and _baris_judul(ws, bawah, kolom) is None:
            bawah -= 1
        gabung = _sel_gabung(ws, atas, bawah)
        label, grup, angka = {}, {}, {}
        for c in kolom:
            bag = []
            for rr in range(atas, bawah + 1):
                if _kode_kolom(ws, rr, kolom):
                    continue
                v, induk = gabung.get((rr, c), (ws.cell(rr, c).value, False))
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    angka.setdefault(c, v)  # mis. tarif pajak di bawah judul "Pajak"
                    continue
                t = re.sub(r"\s+", " ", re.sub(r"[,;:]+", " ", _t(v).upper())).strip()
                if induk and t:  # judul gabungan di atas sub-judul: nama kelompok (HPS, PENAWARAN, ...)
                    grup[c] = t
                    continue
                if t and not re.fullmatch(r"\(?RP\.?\)?|\( ?RP ?\)", t) and (not bag or bag[-1] != t):
                    bag.append(t)
            if bag:
                label[c] = " ".join(bag)
        k, harga, jumlah, pajak = {}, [], [], []
        for c, t in label.items():
            rapat = t.replace(" ", "").rstrip(".")
            if "VOLUME" in t or rapat in ("VOL", "KUANTITAS", "QTY"):
                k.setdefault("vol", c)
            elif re.search(r"JUMLAH|JML|TOTAL|AMOUNT", t):
                jumlah.append(c)
            elif re.search(r"HARGA|^H SAT|^HRG|UNIT PRICE|^H\.? ?SATUAN", t):
                harga.append(c)
            elif re.search(r"PAJAK|PPN", t):
                pajak.append(c)
            elif rapat in ("SAT", "SATUAN"):
                k.setdefault("sat", c)
            elif rapat in ("NO", "NOMOR", "N0"):
                k.setdefault("no", c)
            elif re.search(r"URAIAN|PEKERJAAN|ITEM|JENIS|DESKRIPSI|DESCRIPTION", t):
                k.setdefault("uraian", c)
            elif re.fullmatch(r"KODE.*|ANALISA.*", t):
                k.setdefault("kode", c)
        if "uraian" not in k and "no" in k:
            k["uraian"] = k["no"] + 1
        if not harga or not {"uraian", "vol"} <= set(k):
            continue
        # kelompok harga: tiap kolom harga satuan + kolom jumlah/pajak sampai kolom harga berikutnya
        kelompok = []
        for i, ch in enumerate(sorted(harga)):
            batas = sorted(harga)[i + 1] if i + 1 < len(harga) else maks_c + 1
            nama = next((grup[c] for c in range(ch, -1, -1) if c in grup and
                         all(c2 not in harga or c2 == ch for c2 in range(c, ch + 1))), "")

            def milik(c):  # kolom di bawah judul kelompok yang sama (bukan kelompok lain di kanannya)
                return not nama or grup.get(c) in (nama, None)
            jml = [c for c in jumlah if ch < c < batas and milik(c)]
            pjk = [c for c in pajak if ch < c < batas and milik(c)]
            # jumlah sebelum pajak: berlabel SBLM/SEBELUM/EXCL/TANPA, atau yang tidak menyebut pajak
            sblm = [c for c in jml if re.search(r"SBLM|SEBELUM|EXCL|TANPA", label[c])] or \
                [c for c in jml if not re.search(r"PAJAK|PPN|TERMASUK|INCL", label[c])]
            if pjk and len(jml) > 1 and not any(re.search(r"SBLM|SEBELUM|EXCL|TANPA", label[c]) for c in jml):
                sblm = [c for c in jml if c < pjk[0]] or sblm  # Total | Pajak | Jml: total sebelum kolom pajak
            tarif = next((angka[c] for c in pjk if c in angka), None)
            # volume milik kelompok (mis. VOLUME di bawah judul 'MC.O'), bila judul kelompok menaunginya
            vol_g = next((c for c in sorted(label) if nama and grup.get(c) == nama and c < ch and
                          ("VOLUME" in label[c] or label[c].replace(" ", "") in ("VOL", "VOL."))), None)
            kelompok.append({"nama": nama or label[ch].title(), "harga": ch, "vol": vol_g,
                             "jumlah": (sblm or jml or [None])[0],
                             "jumlah_pajak": next((c for c in jml if c not in sblm[:1]), None),
                             "pajak": pjk[0] if pjk else None,
                             "tarif": (tarif / 100 if tarif and tarif > 1 else tarif) or None})
        k["vol_umum"] = k["vol"]
        k["kelompok"] = kelompok
        pakai_kelompok(k, len(kelompok) - 1)  # bawaan: paling kanan (hasil akhir)
        k["baris"] = bawah
        k["baris_kepala"] = r
        k["label"] = label
        return k
    return None


def _sel_gabung(ws, atas, bawah):
    """{(baris, kolom): (nilai sel kiri-atas, induk)} untuk sel gabungan di pita judul. induk = gabungan beberapa
    kolom yang di bawahnya masih ada sub-judul (mis. 'HPS' di atas H.SATUAN / Total / Pajak / Jml)."""
    hasil = {}
    kolom = range(1, min(ws.max_column, 40) + 1)
    for rg in getattr(ws, "merged_cells", None) and ws.merged_cells.ranges or ():
        if rg.max_row < atas or rg.min_row > bawah:
            continue
        v = ws.cell(rg.min_row, rg.min_col).value
        induk = rg.max_col > rg.min_col and any(
            _t(ws.cell(rr, c).value) for rr in range(rg.max_row + 1, bawah + 1) if not _kode_kolom(ws, rr, kolom)
            for c in range(rg.min_col, rg.max_col + 1))
        for rr in range(max(rg.min_row, atas), min(rg.max_row, bawah) + 1):
            for c in range(rg.min_col, rg.max_col + 1):
                # gabungan vertikal: nilai hanya di baris teratas (jangan diulang)
                hasil[(rr, c)] = (v if rr == rg.min_row else None, induk)
    return hasil


def pakai_kelompok(k, i):
    """Ganti kolom harga/jumlah ke kelompok harga ke-i (mis. HPS / penawaran / negosiasi)."""
    g = k["kelompok"][i]
    k["harga"] = g["harga"]
    k["vol"] = g.get("vol") or k.get("vol_umum") or k["vol"]
    if g["jumlah"]:
        k["jumlah"] = g["jumlah"]
    else:
        k.pop("jumlah", None)
    return k


def _rekap_analisa(wbv, wbf):
    """{(sheet, baris): (kode, uraian)} untuk sheet rekap analisa (mis. 'REKAP ANA')."""
    hasil = {}
    for ws in wbv.worksheets:
        nm = ws.title.strip().upper()
        if not (nm.startswith("REKAP ANA") or "REKAP ANALISA" in nm or nm == "DHSP"):
            continue
        for r in range(1, ws.max_row + 1):
            kode, uraian = _t(ws.cell(r, 1).value), _t(ws.cell(r, 2).value)
            if kode and uraian:
                hasil[(ws.title, r)] = (kode, uraian)
    return hasil


_CACHE_KONVERSI = {}


def siapkan_xlsx(path):
    """Kembalikan path .xlsx yang bisa dibaca openpyxl. File .xls / .xlsx berformat lama (OLE) atau ber-password
    diubah dulu ke .xlsx sementara lewat Excel (Windows) atau LibreOffice."""
    if not os.path.exists(path):
        raise SystemExit(f"File tidak ditemukan: {path}")
    try:
        with open(path, "rb") as f:
            kepala = f.read(8)
    except OSError as e:
        raise SystemExit(f"File tidak bisa dibuka ({e}). Bila file ada di Google Drive 'Other computers', "
                         "salin dulu ke folder lokal (mis. Desktop) lalu pilih salinannya.")
    if kepala[:2] == b"PK":
        return path
    if not kepala:
        raise SystemExit("File kosong / belum terunduh dari Google Drive. Buka foldernya di Explorer, klik kanan "
                         "file -> 'Available offline' / salin ke folder lokal, lalu pilih lagi.")
    if path in _CACHE_KONVERSI and os.path.exists(_CACHE_KONVERSI[path]):
        return _CACHE_KONVERSI[path]
    if kepala[:4] != b"\xd0\xcf\x11\xe0":
        raise SystemExit("Isi file bukan workbook Excel (.xlsx/.xls). Buka di Excel lalu Save As 'Excel Workbook "
                         "(.xlsx)'.")
    # format Excel 97-2003 (.xls) atau .xlsx terenkripsi password -> ubah ke .xlsx sementara
    import tempfile
    tmpd = tempfile.mkdtemp(prefix="rab_xlsx_")
    tujuan = os.path.join(tmpd, os.path.splitext(os.path.basename(path))[0] + ".xlsx")
    galat = []
    if sys.platform.startswith("win"):
        try:
            import win32com.client as wc
            try:
                import pythoncom
                pythoncom.CoInitialize()
            except Exception:
                pass
            xl = wc.DispatchEx("Excel.Application")
            xl.Visible, xl.DisplayAlerts = False, False
            try:
                wb = xl.Workbooks.Open(os.path.abspath(path), UpdateLinks=0, ReadOnly=True)
                wb.SaveAs(tujuan, FileFormat=51)
                wb.Close(False)
            finally:
                xl.Quit()
        except Exception as e:  # noqa: BLE001
            galat.append(f"Excel: {e}")
    if not os.path.exists(tujuan):
        import shutil
        import subprocess
        exe = shutil.which("soffice") or shutil.which("libreoffice")
        if exe:
            try:
                subprocess.run([exe, "--headless", "--convert-to", "xlsx", "--outdir", tmpd, path],
                               capture_output=True, timeout=300)
            except Exception as e:  # noqa: BLE001
                galat.append(f"LibreOffice: {e}")
    if not os.path.exists(tujuan):
        raise SystemExit("File RAB berformat Excel lama (.xls) atau dikunci password, dan tidak bisa diubah otomatis"
                         + (f" ({'; '.join(galat)})" if galat else "") +
                         ". Buka di Excel (masukkan password bila diminta), lalu File > Save As > 'Excel Workbook "
                         "(.xlsx)' tanpa password, dan pilih file hasil simpanan itu.")
    _CACHE_KONVERSI[path] = tujuan
    return tujuan


def daftar_sheet(path, awalan=("RAB",)):
    """Semua sheet di file + apakah tabel RAB (kepala VOLUME/SAT/HARGA) terdeteksi, untuk dipilih pengguna.
    Kembalikan (path_xlsx_siap, [ {nama, terlihat, tabel, item, saran} ]); 'saran' = pilihan otomatis."""
    siap = siapkan_xlsx(path)
    wb = openpyxl.load_workbook(siap, data_only=True)
    otomatis, _ = cari_sheet_rab(wb, awalan)
    hasil = []
    for ws in wb.worksheets:
        k = _kepala(ws)
        n = 0
        if k:
            kv = k.get("vol")
            for r in range(k["baris"] + 1, min(ws.max_row, k["baris"] + 2000) + 1):
                if kv and _num(ws.cell(r, kv).value):
                    n += 1
        kel = []
        for g in (k or {}).get("kelompok", []):
            tot = 0.0
            if g["jumlah"]:
                for r in range(k["baris"] + 1, min(ws.max_row, k["baris"] + 2000) + 1):
                    if k.get("vol") and _num(ws.cell(r, k["vol"]).value):
                        tot += _num(ws.cell(r, g["jumlah"]).value) or 0
            kel.append(dict(g, total=tot))
        hasil.append({"nama": ws.title, "terlihat": ws.sheet_state == "visible", "tabel": bool(k), "item": n,
                      "saran": otomatis is not None and ws.title == otomatis.title, "kelompok": kel})
    if otomatis is None:  # tidak ada sheet bernama RAB...: sarankan tabel terlihat dengan item terbanyak
        calon = [h for h in hasil if h["tabel"] and h["terlihat"]]
        if calon:
            max(calon, key=lambda h: h["item"])["saran"] = True
    return siap, hasil


def baca(path, data_ahsp=None, sheet=None, kelompok=None, ikut_sembunyi=False):
    """Kembalikan dict: {'sheet', 'kepala', 'info': {pekerjaan, lokasi, kegiatan, subkegiatan, program},
    'baris': [ {jenis, no, uraian, sat, vol, harga, jumlah, status, kode, analisa, ket, vol_ref, r, sembunyi} ],
    'ada_sheet_analisa', 'ppn', 'backup': nama sheet backup volume}
    ikut_sembunyi=True: baris yang di-hide ikut dibaca (ditandai 'sembunyi') supaya di laporan turunannya
    (MC-0 -> TS -> Mingguan) ikut tersembunyi; bawaan (False): baris di-hide diabaikan."""
    asli = path
    path = siapkan_xlsx(path)
    wbf = openpyxl.load_workbook(path)
    wbv = openpyxl.load_workbook(path, data_only=True)
    if sheet:
        if sheet not in wbv.sheetnames:
            raise SystemExit(f"Sheet '{sheet}' tidak ada di file itu.")
        wsv = wbv[sheet]
        k = _kepala(wsv)
        if not k:
            raise SystemExit(f"Sheet '{sheet}': kepala tabel (VOLUME / SAT / HARGA) tidak ditemukan. "
                             "Pilih sheet lain.")
    else:
        wsv, k = cari_sheet_rab(wbv)
    if wsv is None:
        raise SystemExit("Sheet RAB (kepala VOLUME / SAT / HARGA) tidak ditemukan di file itu.")
    if kelompok is not None and len(k.get("kelompok", [])) > 1:
        if not 0 <= kelompok < len(k["kelompok"]):
            raise SystemExit(f"Kelompok harga ke-{kelompok + 1} tidak ada (ada {len(k['kelompok'])}).")
        pakai_kelompok(k, kelompok)
    wsf = wbf[wsv.title]
    rekap = _rekap_analisa(wbv, wbf)
    nama_sheet = {ws.title for ws in wbv.worksheets}
    sheet_analisa = [n for n in nama_sheet if re.match(r"^\s*\d+(\.\d+)*\.?\s+\S", n) or n.strip().upper().startswith(
        ("ANALISA", "AHSP"))]
    ada_analisa = bool(rekap or sheet_analisa)
    # info kop
    info = {}
    for r in range(1, k["baris"]):
        for c in range(1, 8):
            lb = _t(wsv.cell(r, c).value).upper().rstrip(":").strip()
            if not lb:
                continue
            val = next((_t(wsv.cell(r, cc).value) for cc in range(c + 1, c + 6)
                        if _t(wsv.cell(r, cc).value) not in ("", ":")), "")
            for kunci, awal in (("program", "PROGRAM"), ("kegiatan", "KEGIATAN"), ("subkegiatan", "SUB"),
                                ("pekerjaan", "PEKERJAAN"), ("lokasi", "LOKASI"), ("tahun", "TAHUN"),
                                ("kontraktor", "PENYEDIA"), ("kontraktor", "KONTRAKTOR")):
                if lb.startswith(awal) and kunci not in info and val:
                    if kunci == "kegiatan" and lb.startswith("SUB"):
                        continue
                    info[kunci] = val
    baris, induk, cache = [], None, {}

    def status_harga(r, dalam=0):
        """('analisa'|'tanpa'|'rusak', kode, uraian, keterangan) dengan mengikuti rujukan sel."""
        if (wsf.title, r) in cache:
            return cache[(wsf.title, r)]
        f = wsf.cell(r, k["harga"]).value
        hasil = ("tanpa", "", "", "harga diketik langsung (tanpa analisa)")
        if isinstance(f, str) and f.startswith("="):
            if "#REF" in f.upper():
                hasil = ("rusak", "", "", f"rujukan analisa rusak ({f})")
            else:
                m = RE_SELREF.match(f.strip())
                if m:
                    sh = m.group(1) or m.group(2)
                    rr = int(m.group(4))
                    if not sh or sh == wsf.title:
                        if dalam < 20 and rr != r:
                            sub = status_harga(rr, dalam + 1)
                            hasil = (sub[0], sub[1], sub[2], sub[3] if sub[0] != "analisa" else f"ikut harga baris {rr}")
                    elif sh not in nama_sheet:
                        hasil = ("rusak", "", "", f"sheet '{sh}' tidak ada")
                    elif (sh, rr) in rekap:
                        kode, ur = rekap[(sh, rr)]
                        hasil = ("analisa", kode, ur, f"{sh}!{m.group(3)}{rr}")
                    else:
                        kode = _t(wbv[sh].cell(rr, 1).value) if sh in wbv.sheetnames else ""
                        hasil = ("analisa", kode, "", f"{sh}!{m.group(3)}{rr}")
                elif re.search(r"(REKAP|ANA|'?\d+(\.\d+)*\.? )", f.upper()):
                    hasil = ("analisa", "", "", f"rumus: {f[:40]}")
                else:
                    hasil = ("tanpa", "", "", f"rumus tanpa rujukan analisa ({f[:40]})")
        cache[(wsf.title, r)] = hasil
        return hasil

    kol_no = k.get("no", 1)
    batas = min(x for x in (k.get("sat"), k["vol"]) if x)
    sembunyi_kol = {c for c in range(1, min(wsv.max_column, 40) + 1) if kolom_tersembunyi(wsv, c)}
    n_lewat = 0
    kosong = []  # baris kosong tepat sebelum baris berikutnya (spasi RAB, ditiru di RAB/MC-0 hasil)
    maks_c = min(wsv.max_column, 15)
    for r in range(k["baris"] + 1, wsv.max_row + 1):
        sembunyi = baris_tersembunyi(wsv, r)
        if sembunyi and not ikut_sembunyi:  # baris di-hide di RAB: diabaikan
            if any(wsv.cell(r, c).value not in (None, "") for c in range(1, min(wsv.max_column, 15) + 1)):
                n_lewat += 1
            continue
        # uraian = teks pertama di antara kolom NO dan kolom SAT/VOLUME; tanda '-' sebelumnya = sub-item
        ur, strip = "", False
        for c in range(kol_no + 1, batas):
            if c in sembunyi_kol:
                continue
            t = _t(wsv.cell(r, c).value)
            if t == "-":
                strip = True
                continue
            if t and not _num(wsv.cell(r, c).value):
                ur = t
                break
        if strip and ur:
            ur = "- " + ur
        no = _t(wsv.cell(r, kol_no).value) or _t(wsv.cell(r, max(1, kol_no - 1)).value)
        sat = _t(wsv.cell(r, k["sat"]).value) if "sat" in k else ""
        vol = _num(wsv.cell(r, k["vol"]).value)
        harga = _num(wsv.cell(r, k["harga"]).value)
        up = ur.upper()
        teks_baris = " | ".join(_t(wsv.cell(r, c).value).upper() for c in range(kol_no, min(wsv.max_column, 14) + 1))
        if re.search(r"(^| \| )(REALISASI|PAJAK|PPN\b|PAGU|SELISIH|TERBILANG|DIBULATKAN|PEMBULATAN|REAL COST)", teks_baris) \
                and harga is None or re.search(r"(^| \| )(REALISASI|PAJAK \d|PPN \d|PAGU|TERBILANG)", teks_baris):
            break  # akhir tabel RAB (rekap total di bawahnya bukan item)
        if not ur:
            if all(wsv.cell(r, c).value in (None, "") for c in range(1, maks_c + 1)):
                kosong.append(r)
            else:
                kosong = []
            continue
        kosong_sebelum, kosong = kosong, []
        if re.match(r"^(TOTAL|JUMLAH|SUB ?TOTAL|REAL COST|PPN|DIBULATKAN|TERBILANG)", up) or \
                re.match(r"^(TOTAL|JUMLAH)", _t(wsv.cell(r, k["harga"]).value).upper()):
            continue
        if re.match(r"^\d+(\.\d+)?$", ur) and r <= k["baris"] + 2:
            continue  # baris nomor kolom (1 2 3 ...)
        if not sat and harga is None:
            kode_no = no.upper()
            if re.match(r"^[A-Z]\.[IVX]+\.[A-Z]\.?$", kode_no) or re.match(r"^[IVX]+\.\d+\.?$", kode_no):
                jenis = "subgrup"  # dicek dulu: 'II.1 Pekerjaan ...' adalah sub-grup, bukan grup
            elif re.match(r"^[A-Z]{1,4}\.?$", kode_no) or re.match(r"^[IVX]+\.?$", kode_no) or up.startswith(
                    "PEKERJAAN") and kode_no.count(".") <= 1 and not kode_no[:1].isdigit():
                jenis = "grup"
            else:
                jenis = "induk"
            if jenis == "induk":
                induk = ur
            elif jenis in ("grup", "subgrup"):
                induk = None
            baris.append({"r": r, "jenis": jenis, "no": no, "uraian": ur, "sat": "", "vol": None, "harga": None,
                          "status": "", "kode": "", "analisa": "", "ket": "", "sembunyi": sembunyi,
                          "kosong_sebelum": kosong_sebelum})
            continue
        sub = up.startswith("-") or (induk and not _t(wsv.cell(r, kol_no).value))
        st, kode, an, ket = status_harga(r)
        fv = wsf.cell(r, k["vol"]).value
        vol_ref = None
        if isinstance(fv, str) and fv.startswith("="):
            m = RE_SELREF.match(fv.strip())
            if m and (m.group(1) or m.group(2)):
                vol_ref = (m.group(1) or m.group(2), f"{m.group(3)}{m.group(4)}")
        item = {"r": r, "jenis": "subitem" if sub else "item", "no": no, "uraian": ur.lstrip("- ").strip(),
                "induk": induk if sub else None, "sat": sat, "vol": vol, "harga": harga,
                "jumlah": _num(wsv.cell(r, k.get("jumlah", k["harga"] + 1)).value), "status": st, "kode": kode,
                "analisa": an, "ket": ket, "vol_ref": vol_ref, "sembunyi": sembunyi,
                "kosong_sebelum": kosong_sebelum}
        if not sub:
            induk = None
        if not ada_analisa and data_ahsp:
            import ahsp_ck as ck
            c = ck.telusuri(item["uraian"], sat, harga, data_ahsp)
            stt = ck.status(c[0] if c else None)
            if stt != "Tidak ditemukan":
                a = c[0]["analisa"]
                item.update(status="ahsp", kode=c[0]["kode"], analisa=a["uraian"], ket=f"AHSP CK 2025 ({stt})")
            else:
                item.update(status="tanpa", ket="tidak ada analisa di file & tidak tertelusur ke AHSP")
        if vol in (None, 0):
            item["ket"] = (item["ket"] + "; " if item["ket"] else "") + "volume kosong / 0"
        jml = item["jumlah"]
        if vol and harga and (jml is None or abs(jml - vol * harga) > max(1.0, 0.001 * vol * harga)):
            item["jumlah_beda"] = True
            item["ket"] = (item["ket"] + "; " if item["ket"] else "") + (
                "jumlah harga KOSONG di RAB asli (tidak ikut total)" if not jml else
                f"jumlah harga di RAB asli ({jml:,.0f}) ≠ volume × harga ({vol * harga:,.0f})")
        baris.append(item)
    # PPN dari sheet rekap
    ppn = None
    for ws in wbv.worksheets:
        if ws.title.strip().upper().startswith("REKAP") and "ANA" not in ws.title.upper():
            for row in ws.iter_rows(values_only=True):
                for v in row:
                    m = re.search(r"PPN\s*(\d+(?:[.,]\d+)?)\s*%", _t(v).upper())
                    if m:
                        ppn = float(m.group(1).replace(",", ".")) / 100
                        break
                if ppn:
                    break
    if ppn is None:  # pajak per item di kolom kelompok harga (mis. lampiran BA negosiasi)
        g = next((g for g in k.get("kelompok", []) if g["harga"] == k["harga"]), None)
        if g and g.get("tarif"):
            ppn = round(g["tarif"], 4)
    backup = next((ws.title for ws in wbv.worksheets if ws.title.strip().upper().startswith(("BACKUP", "BACK UP"))),
                  None)
    return {"path": path, "asli": asli, "sheet": wsv.title, "kepala": k, "info": info, "baris": baris,
            "ada_sheet_analisa": ada_analisa, "ppn": ppn, "backup": backup, "baris_tersembunyi": n_lewat}


def item_saja(rab):
    return [b for b in rab["baris"] if b["jenis"] in ("item", "subitem")]


def perlu_peringatan(b):
    return b["jenis"] in ("item", "subitem") and (b["status"] in ("tanpa", "rusak") or b.get("jumlah_beda"))


def ringkas(rab):
    it = item_saja(rab)
    hit = {}
    for b in it:
        hit[b["status"]] = hit.get(b["status"], 0) + 1
    return len(it), hit, [b for b in it if perlu_peringatan(b)]


def tulis_laporan(rab, path):
    """Excel hasil scan: semua baris RAB, item tanpa analisa / rujukan rusak diberi warna KUNING."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Cek RAB"
    n, hit, kuning = ringkas(rab)
    ws["A1"] = f"CEK ANALISA RAB — {os.path.basename(rab.get('asli') or rab['path'])} (sheet '{rab['sheet']}')"
    ws["A1"].font = Font(bold=True, size=13)
    it = item_saja(rab)
    tot_file = sum(b["jumlah"] or 0 for b in it)
    tot_hit = sum((b["vol"] or 0) * (b["harga"] or 0) for b in it)
    ws["A2"] = (f"{n} item: " + ", ".join(f"{k} {v}" for k, v in sorted(hit.items())) +
                f".  Baris KUNING = belum ada analisa, rujukan analisa rusak, atau jumlah harga tidak sesuai "
                f"({len(kuning)} item).")
    ws["A3"] = (f"Total jumlah harga di RAB asli: {tot_file:,.2f}   |   total volume × harga: {tot_hit:,.2f}" +
                ("   ← BEDA, cek baris kuning" if abs(tot_file - tot_hit) > 1 else ""))
    kepala = ["Baris", "No", "Uraian pekerjaan", "Sat", "Volume", "Harga satuan", "Status analisa", "Kode analisa",
              "Uraian analisa", "Keterangan"]
    for c, h in enumerate(kepala, 1):
        x = ws.cell(4, c, h)
        x.font, x.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F3864")
        x.alignment = Alignment(horizontal="center", wrap_text=True)
    garis = Side(style="thin", color="BFBFBF")
    label = {"analisa": "Ada analisa", "ahsp": "AHSP bawaan", "tanpa": "BELUM ADA", "rusak": "RUJUKAN RUSAK"}
    r = 4
    for b in rab["baris"]:
        r += 1
        isi = [b["r"], b["no"], b["uraian"] if b["jenis"] != "subitem" else "   - " + b["uraian"], b["sat"],
               b["vol"], b["harga"], label.get(b["status"], ""), b["kode"], b["analisa"], b["ket"]]
        for c, v in enumerate(isi, 1):
            x = ws.cell(r, c, v)
            x.border = Border(left=garis, right=garis, top=garis, bottom=garis)
            x.alignment = Alignment(vertical="top", wrap_text=c in (3, 9, 10))
            if c in (5, 6):
                x.number_format = "#,##0.00"
            if b["jenis"] in ("grup", "subgrup", "induk"):
                x.font = Font(bold=True)
        if perlu_peringatan(b):
            for c in range(1, len(kepala) + 1):
                ws.cell(r, c).fill = PatternFill("solid", fgColor=KUNING)
    for kol, lb in zip("ABCDEFGHIJ", (6, 9, 55, 6, 10, 14, 15, 14, 50, 45)):
        ws.column_dimensions[kol].width = lb
    ws.freeze_panes = "C5"
    ws.cell(4, 1).value = "Baris"
    wb.save(path)
    return path


if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser(description="Baca & scan analisa RAB")
    ap.add_argument("rab")
    ap.add_argument("--laporan", default="")
    a = ap.parse_args()
    data = None
    rab = baca(a.rab)
    if not rab["ada_sheet_analisa"]:
        import ahsp_ck as ck
        import laporan_lengkap as ll
        data = ck.muat(os.path.join(ll.SKILL_DIR, "template", "ahsp_ck_2025.json"))
        rab = baca(a.rab, data)
    n, hit, kuning = ringkas(rab)
    print(f"Sheet RAB: {rab['sheet']}  | info: {rab['info']}  | PPN: {rab['ppn']}  | backup: {rab['backup']}")
    print(f"{n} item: {hit}")
    for b in kuning:
        print(f"  KUNING baris {b['r']}: {b['uraian'][:60]} ({b['sat']}) — {b['ket']}")
    if a.laporan:
        tulis_laporan(rab, a.laporan)
        print(f"Selesai: {a.laporan}")
    sys.exit(0)
