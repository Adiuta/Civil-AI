#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Sampul (cover) laporan fisik: satu sheet COVER berisi sampul laporan yang dibuat, ditumpuk ke bawah
(1 sampul = 1 halaman).

Template: template/TEMPLATE COVER.xlsx (1 sampul berisi isian <kop dinas>, <judul>, <pekerjaan>, <no spk>,
<tgl>, <kop kontraktor>, <kop Pengawas>). Sheet COVER template laporan fisik diganti sheet itu, bloknya
disalin ke bawah sebanyak sampul yang diminta, lalu isian diganti nilai (data kontrak kosong = dibiarkan kosong).

Tiap sampul diberi penanda di kolom K baris pertamanya (mis. 'cover:mingguan:III', di luar area cetak) supaya
saat ditambahkan ke file yang sudah punya COVER, sampul yang sama tidak tergandakan (kantor.gabung_ke).
"""
import datetime as dt
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

SHEET = "COVER"
TERAKHIR = None        # argumen bangun() terakhir (kantor.gabung_ke membangun sampul langsung di file tujuan)
TINGGI = 43            # baris per sampul (template cover baris 1-43; tanpa baris sela -> tanpa halaman kosong)
TINGGI_LAMA = 44       # susunan sampul build lama (ada 1 baris sela)
KOL_PENANDA = 11       # K
LEBAR_BLOK = 11        # kolom per blok sampul (A..K); blok jenis laporan berikutnya di kanannya
ANGKA = ["", "SATU", "DUA", "TIGA", "EMPAT", "LIMA", "ENAM", "TUJUH", "DELAPAN", "SEMBILAN", "SEPULUH",
         "SEBELAS", "DUA BELAS", "TIGA BELAS", "EMPAT BELAS", "LIMA BELAS", "ENAM BELAS", "TUJUH BELAS",
         "DELAPAN BELAS", "SEMBILAN BELAS", "DUA PULUH", "DUA PULUH SATU", "DUA PULUH DUA", "DUA PULUH TIGA",
         "DUA PULUH EMPAT", "DUA PULUH LIMA", "DUA PULUH ENAM", "DUA PULUH TUJUH", "DUA PULUH DELAPAN",
         "DUA PULUH SEMBILAN", "TIGA PULUH"]
ROMAWI = ["", "I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII", "XIII", "XIV", "XV",
          "XVI", "XVII", "XVIII", "XIX", "XX", "XXI", "XXII", "XXIII", "XXIV", "XXV", "XXVI", "XXVII",
          "XXVIII", "XXIX", "XXX"]
BULAN = ["", "JANUARI", "FEBRUARI", "MARET", "APRIL", "MEI", "JUNI", "JULI", "AGUSTUS", "SEPTEMBER", "OKTOBER",
         "NOVEMBER", "DESEMBER"]


def tgl(d):
    if isinstance(d, str):
        d = dt.date.fromisoformat(d[:10])
    return f"{d.day:02d} {BULAN[d.month]} {d.year}"


def penanda(c):
    return f"cover:{c['jenis']}" + (f":{c['no']}" if c.get("no") else "")


def _bersih(v):
    if v is None or v == "" or (isinstance(v, (int, float)) and v == 0) or \
            (isinstance(v, str) and ("1899" in v or v.strip() in ("0", "#NAME?", "#VALUE!", "#N/A", "Hari Kalender",
                                                                   "Rp. 0.00", "Rp 0"))):
        return None
    if isinstance(v, float) and v.is_integer():
        return int(v)
    if isinstance(v, str) and v.startswith("="):
        return "'" + v
    return v


_POLA_DB = None


def _rujuk_db(f):
    """True bila rumus hanya merujuk sheet Database / nama range data kontrak (bukan sheet lain)."""
    import re
    import laporan_lengkap as ll
    global _POLA_DB
    if _POLA_DB is None:
        nama = sorted({v for v in ll.NAMA_DB.values() if "!" not in v}, key=len, reverse=True)
        _POLA_DB = re.compile(r"Database[.!]|\b(" + "|".join(nama) + r")\b", re.I)
    if not _POLA_DB.search(f):
        return False
    tanpa_teks = re.sub(r'"[^"]*"', "", f)
    lain = re.findall(r"(?:'([^']+)'|([A-Za-z_][\w ]*))[!.]\$?[A-Za-z]{1,3}\$?\d", tanpa_teks)
    return all((a or b).strip().lstrip("$").upper() == "DATABASE" for a, b in lain)


def bekukan(k, sh, r1, c1, r2, c2, lewati=()):
    """Ganti rumus (termasuk rumus array {=...}) di blok dengan nilai hasil hitungnya, kecuali baris `lewati` dan
    rumus yang merujuk Database / data kontrak: rumus itu dibiarkan (link), supaya edit di Database ikut berubah."""
    k.hitung()
    rum = k.baca_rumus_blok(sh, r1, c1, r2, c2)
    nil = k.baca_blok(sh, r1, c1, r2, c2)
    n = 0
    for ri, (fr, vr) in enumerate(zip(rum, nil)):
        if r1 + ri in lewati:
            continue
        for ci, f in enumerate(fr):
            if isinstance(f, str) and (f.startswith("=") or f.startswith("{=")) and not _rujuk_db(f):
                k.tulis(sh, r1 + ri, c1 + ci, _bersih(vr[ci]))
                n += 1
    return n


TEMPLATE_COVER = os.path.join((getattr(sys, "_MEIPASS", "") if getattr(sys, "frozen", False) else
                               os.path.dirname(os.path.dirname(os.path.abspath(__file__)))),
                              "template", "TEMPLATE COVER.xlsx")
JUDUL = {"fisik": "LAPORAN FISIK", "mc0": "MUTUAL CHECK ( MC-0 )", "mc100": "MUTUAL CHECK ( MC-100 )",
         "ts": "TIME SCHEDULE", "mingguan": "LAPORAN MINGGUAN", "bulanan": "LAPORAN BULANAN",
         "addendum": "ADDENDUM / CCO", "realpel": "REALISASI PELAKSANAAN"}
BULAN_ID = ["", "Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober",
            "November", "Desember"]


def pola_cover(path=TEMPLATE_COVER):
    """Letak isian template cover: {nama: (r1, c1, r2, c2)} dari sel bertanda <...> (area gabungan ikut).
    'sub' = daftar baris gabungan kosong di bawah <judul> (ke- & periode)."""
    import openpyxl
    ws = openpyxl.load_workbook(path)["COVER"]
    gabung = list(ws.merged_cells.ranges)

    def area(r, c):
        m = next((g for g in gabung if g.min_row <= r <= g.max_row and g.min_col <= c <= g.max_col), None)
        return (m.min_row, m.min_col, m.max_row, m.max_col) if m else (r, c, r, c)
    pola = {}
    for row in ws.iter_rows(max_row=TINGGI):
        for sel in row:
            v = sel.value
            if isinstance(v, str) and v.strip().startswith("<") and ">" in v:
                t = v.strip()[1:v.strip().index(">")].lower()
                key = ("kop_dinas" if "dinas" in t else "kop_kontraktor" if "kontraktor" in t else
                       "kop_pengawas" if "pengawas" in t or "konsultan" in t else "judul" if "judul" in t else
                       "pekerjaan" if "pekerjaan" in t else "nospk" if "spk" in t else "tgl" if "tgl" in t or
                       "tanggal" in t else None)
                if key:
                    pola[key] = area(sel.row, sel.column)
    if "judul" in pola:
        r1, c1, r2, c2 = pola["judul"]
        batas = min([v[0] for k_, v in pola.items() if v[0] > r2] or [r2 + 6])
        pola["sub"] = sorted({(g.min_row, g.min_col, g.max_row, g.max_col) for g in gabung
                              if g.min_col == c1 and r2 < g.min_row < batas})
    return pola


def tgl_id(d):
    d = d if isinstance(d, (dt.date, dt.datetime)) else None
    return f"{d.day:02d} {BULAN_ID[d.month]} {d.year}" if d else ""


def bangun(k, daftar, data=None, kop_dinas=None, kop_pengawas=None, kop_kontraktor=None, log=print, nama=SHEET,
           tambah=False):
    """Sheet COVER = tumpukan sampul `daftar` dari template cover (TEMPLATE COVER.xlsx, 1 sampul = 1 halaman):
    [{jenis: fisik|mc0|mc100|ts|mingguan|bulanan|addendum, no: 'III' (mingguan/bulanan), mulai, akhir, judul}].
    Kop dinas/kontraktor/pengawas = gambar dari PC; tanpa gambar: nama dari data kontrak (kosong bila kosong)."""
    import jadwal as jd
    import laporan_lengkap as ll
    if not daftar:
        return
    global TERAKHIR
    TERAKHIR = {"daftar": daftar, "data": data, "kop_dinas": kop_dinas, "kop_pengawas": kop_pengawas,
                "kop_kontraktor": kop_kontraktor}  # dibangun ulang langsung di file tujuan saat digabung
    P = pola_cover()
    shs = k.sheets()
    # susunan: 1 blok kolom (A..K, 11 kolom) per jenis laporan berderet ke kanan; sampul sejenis (mingguan,
    # bulanan, ...) bertumpuk ke bawah di bloknya. blok = [(kunci jenis, jumlah sampul)]
    blok, pen_lama = [], set()
    lama = tambah and nama in shs and str(k.baca(nama, 1, KOL_PENANDA) or "").startswith("cover:")
    if lama:
        for b in range(40):
            c_pen = KOL_PENANDA + b * LEBAR_BLOK
            p0 = str(k.baca(nama, 1, c_pen) or "")
            if not p0.startswith("cover:"):
                break
            # jarak antar-sampul di blok ini: 43 (sekarang) atau 44 (file lama, ada baris sela)
            t_ = TINGGI_LAMA if str(k.baca(nama, 1 + TINGGI_LAMA, c_pen) or "").startswith("cover:") else TINGGI
            n = 0
            while str(k.baca(nama, 1 + n * t_, c_pen) or "").startswith("cover:"):
                pen_lama.add(k.baca(nama, 1 + n * t_, c_pen))
                n += 1
            blok.append([p0.split(":")[1], n, t_])
        for c in daftar:
            if penanda(c) in pen_lama:
                log(f"  - sampul {penanda(c)[6:]} sudah ada di COVER (dilewati)")
        daftar = [c for c in daftar if penanda(c) not in pen_lama]
        if not daftar:
            return
    # letak tiap sampul baru: (blok, baris ke-)
    letak = []
    for c in daftar:
        b = next((i for i, (kunci, *_) in enumerate(blok) if kunci == c["jenis"]), None)
        if b is None:
            blok.append([c["jenis"], 0, TINGGI])
            b = len(blok) - 1
        letak.append((b, blok[b][1]))
        blok[b][1] += 1
    if lama:
        k.impor_sheet(TEMPLATE_COVER, "COVER", "_COVER_TPL")
        sumber = "_COVER_TPL"
    else:
        sesudah = shs[shs.index(nama) + 1] if nama in shs and shs.index(nama) + 1 < len(shs) else None
        if nama in shs:
            if tambah:  # COVER lama bukan susunan app (mis. COVER template lama): simpan terpisah
                k.ganti_nama_sheet(nama, "COVER (lama)")
                log("  * COVER lama bukan susunan sampul app: disimpan sebagai 'COVER (lama)'")
            else:
                k.hapus_sheet(nama)
        k.impor_sheet(TEMPLATE_COVER, "COVER", nama, sebelum=sesudah)
        sumber = nama  # blok kiri-atas masih template kosong: sumber salinan (disalin sebelum diisi)
    for b, i in letak:  # blok template (tanpa gambar) ke tempatnya; gambar kop dipasang langsung nanti
        if (b, i) != (0, 0) or lama:
            k.salin_blok(sumber, 1, 1, TINGGI, LEBAR_BLOK, nama, 1 + i * blok[b][2], 1 + b * LEBAR_BLOK)
    for b in sorted({b for b, _ in letak}):
        if b:
            k.salin_lebar_kolom(sumber, 1, LEBAR_BLOK, nama, 1 + b * LEBAR_BLOK)
    if lama:
        k.hapus_sheet("_COVER_TPL")
    d = data or {}

    def teks(key):
        v = d.get(key)
        return " ".join(str(v).split()) if v not in (None, "") else None

    def kop(key, path, cadangan):
        if key not in P:
            return
        r1, c1, r2, c2 = P[key]
        k.tulis(nama, top + r1 - 1, c1 + dk, None)
        if path and os.path.exists(path):
            k.sisip_gambar(nama, path, top + r1 - 1, c1 + dk, top + r2 - 1, c2 + dk)
        elif cadangan:
            k.tulis(nama, top + r1 - 1, c1 + dk, cadangan)
            if "\n" in cadangan or "CHAR(10)" in cadangan:
                k.bungkus(nama, top + r1 - 1, c1 + dk)

    # semua isian = rumus link ke Database (edit di Database -> cover ikut berubah)
    tata = ll.tata_db(k) if "Database" in k.sheets() else None
    F = [ll.db_ref(x) for x in ("pemda", "dinas1", "dinas2", "alamat")]
    kop_teks = "=MID(" + "&".join(f'IF({f}="","",CHAR(10)&{f})' for f in F) + ",2,999)" if tata else None
    for c, (b, i) in zip(daftar, letak):
        top, dk = 1 + i * blok[b][2], b * LEBAR_BLOK
        isi = {"judul": c.get("judul") or JUDUL.get(c["jenis"], ""),
               "pekerjaan": f"={ll.db_ref('pekerjaan')}" if tata else teks("pekerjaan"),
               "nospk": f"={ll.db_ref('nospk')}" if tata else teks("nospk"),
               "tgl": "=" + ll.rumus_tgl(ll.db_ref("tglspk")) if tata else
               (tgl_id(jd.ke_tanggal(d.get("tglspk"))) or None)}
        for key, v in isi.items():
            if key in P:
                k.tulis(nama, top + P[key][0] - 1, P[key][1] + dk, v or None)
        sub = [None, None, None]
        if c["jenis"] in ("mingguan", "bulanan"):
            n = ROMAWI.index(c["no"]) if c.get("no") in ROMAWI else 0
            ke = ("MINGGU KE - " if c["jenis"] == "mingguan" else "BULAN KE - ") + (c.get("no") or "")
            sub[0] = ke + (f" ( {ANGKA[n]} )" if 0 < n < len(ANGKA) else "")
            if c.get("mulai") and c.get("akhir"):
                sub[1] = "PERIODE :"
                ln = ll.link_periode(tata, d, "minggu" if c["jenis"] == "mingguan" else "bulan", n,
                                     c["mulai"], c["akhir"])
                sub[2] = (f'={ll.rumus_tgl(ln[0], True)}&" s/d "&{ll.rumus_tgl(ln[1], True)}' if ln else
                          f"{tgl(c['mulai'])} s/d {tgl(c['akhir'])}")
        for (r1, c1, _, _), v in zip(P.get("sub", []), sub):
            k.tulis(nama, top + r1 - 1, c1 + dk, v)
        kop("kop_dinas", kop_dinas, kop_teks)
        kop("kop_kontraktor", kop_kontraktor, f"={ll.db_ref('kontraktor')}" if tata else teks("kontraktor"))
        kop("kop_pengawas", kop_pengawas, f"={ll.db_ref('konsultan')}" if tata else teks("konsultan"))
        k.tulis(nama, top, KOL_PENANDA + dk, penanda(c))
        # penanda hanya untuk app: tak terlihat (teksnya bisa meluber ke halaman sampul di sebelah kanannya)
        k.gaya_teks(nama, top, KOL_PENANDA + dk, ukuran=1, warna_hex="FFFFFF")
    # cetak: tiap blok = 1 area (B..J), 1 sampul per halaman, urut blok kiri ke kanan
    k.pemisah_halaman(nama, sorted({1 + i * t_ for _, n_, t_ in blok for i in range(n_)}))
    k.pemisah_kolom(nama, [1 + b * LEBAR_BLOK for b in range(1, len(blok))])
    k.area_cetak_banyak(nama, [(1, 2 + b * LEBAR_BLOK, (n_ - 1) * t_ + TINGGI, 10 + b * LEBAR_BLOK)
                               for b, (_, n_, t_) in enumerate(blok)])
    ada = [nm for nm, p_ in (("dinas", kop_dinas), ("kontraktor", kop_kontraktor), ("pengawas", kop_pengawas))
           if p_ and os.path.exists(p_)]
    log(f"  - COVER: {len(daftar)} sampul " + ("ditambahkan " if lama else "") + "(" +
        ", ".join(penanda(c)[6:] for c in daftar) + "); kop gambar: "
        + (", ".join(ada) if ada else "belum dipilih (nama dari data kontrak)"))
