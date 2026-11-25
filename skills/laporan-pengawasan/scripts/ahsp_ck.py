#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
AHSP Bidang Cipta Karya (format SE Bina Konstruksi No. 30/SE/Dk/2025 — workbook berisi sheet analisa per bidang:
Persiapan, Pembongkaran, Beton, Pasangan Dinding, Plesteran Dan Acian, Penutup Atap, ...).

- baca_workbook(path)  : parse semua sheet analisa -> {kode: analisa}
- simpan_json / muat   : bundel hasil parse (template/ahsp_ck_2025.json) sebagai AHSP bawaan aplikasi
- telusuri(item, ...)  : cari analisa yang paling mungkin dipakai item laporan fisik, dari NAMA (kemiripan kata,
                         satuan) dan HARGA SATUAN RAB (dibanding HSP analisa) -> kode, skor, catatan keanehan

Struktur satu analisa:
  {"kode", "uraian", "satuan", "hsp", "sheet", "baris",
   "tenaga": [(nama, sat, koef)], "bahan": [(nama, sat, koef)], "alat": [(nama, sat, koef)], "catatan": [...]}

Pemakaian CLI:
  python ahsp_ck.py AHSP_CIPTA_KARYA.xlsx --json ../template/ahsp_ck_2025.json
"""
import functools
import json
import math
import os
import re
import sys

LEWATI_SHEET = {"REKAP", "RAB FIX", "BACKUP RAB", "DAFTAR HARGA SATUAN PEKERJAAN", "UPAH BAHAN"}
RE_KODE = re.compile(r"^\d+(\.\d+)+[a-z]?\.?$")
RE_SAT = re.compile(r"\b1\s*(m3|m2|m’|m'|m1|m|kg|buah|bh|titik|unit|set|ls|btg|batang|lembar|ttk|titik|pohon|"
                    r"liter|ltr|zak|ton)\b", re.I)


def _t(v):
    return " ".join(str(v).split()) if v is not None else ""


def norm_sat(s):
    s = _t(s).lower().replace("’", "'").replace("²", "2").replace("³", "3").replace("¹", "1")
    s = s.replace(" ", "").rstrip(".")
    return {"m'": "m1", "m": "m1", "ml": "m1", "mˈ": "m1", "bh": "buah", "unit": "buah", "btg": "batang",
            "ttk": "titik", "ltr": "liter", "lsm": "ls", "lumpsum": "ls"}.get(s, s)


def _num(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    return None


def baca_dhsp(wb):
    """{kode: (uraian, satuan, harga)} dari sheet Daftar Harga Satuan Pekerjaan."""
    nm = next((n for n in wb.sheetnames if n.strip().upper().startswith("DAFTAR HARGA SATUAN")), None)
    hasil = {}
    if not nm:
        return hasil
    for row in wb[nm].iter_rows(values_only=True):
        sel = [x for x in row if x not in (None, "")]
        if len(sel) >= 4 and RE_KODE.match(_t(sel[0]).rstrip()):
            kode = _t(sel[0]).rstrip(".")
            harga = _num(sel[3])
            hasil[kode] = (_t(sel[1]), norm_sat(sel[2]), harga)
    return hasil


def baca_workbook(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    dhsp = baca_dhsp(wb)
    hasil = {}
    for ws in wb.worksheets:
        if ws.title.strip().upper() in LEWATI_SHEET:
            continue
        judul = None          # (kode, uraian, harga dibulatkan, baris)
        cur = None            # analisa yang sedang dibaca
        kol = None            # {"uraian": i, "sat": i, "koef": i, "harga": i}
        seksi = None
        for r, row in enumerate(ws.iter_rows(values_only=True), 1):
            sel = list(row)
            teks = [(i, _t(v)) for i, v in enumerate(sel) if isinstance(v, str) and _t(v)]
            # --- baris judul: kode analisa + uraian
            for i, v in enumerate(sel):
                t = _t(v) if v is not None else ""
                if isinstance(v, (str, float, int)) and RE_KODE.match(t) and t.count(".") >= 1 and i + 1 < len(sel):
                    nxt = next(((j, _t(sel[j])) for j in range(i + 1, min(i + 3, len(sel)))
                                if isinstance(sel[j], str) and _t(sel[j])), None)
                    if nxt and len(nxt[1]) > 8 and not nxt[1].upper().startswith(("NO", "URAIAN")):
                        angka = [_num(x) for x in sel[nxt[0] + 1:] if _num(x)]
                        judul = (t.rstrip("."), nxt[1], angka[0] if angka else None, r)
                        cur, kol, seksi = None, None, None
                    break
            # --- kepala tabel
            up = [x.upper() for _, x in teks]
            if any(x == "URAIAN" for x in up) and any(x.startswith("KOEFISIEN") for x in up):
                kol = {}
                for i, x in teks:
                    u = x.upper()
                    if u == "URAIAN":
                        kol["uraian"] = i
                    elif u.startswith("SAT"):
                        kol["sat"] = i
                    elif u.startswith("KOEFISIEN"):
                        kol["koef"] = i
                    elif u.startswith("HARGA"):
                        kol["harga"] = i
                if judul and r - judul[3] <= 3 and "uraian" in kol and "koef" in kol:
                    kode, uraian, h_bulat, _ = judul
                    d = dhsp.get(kode)
                    sat = d[1] if d else ""
                    m = RE_SAT.search(uraian)
                    sat_u = norm_sat(m.group(1)) if m else ""
                    beda_sat = sat and sat_u and sat != sat_u
                    if not sat or beda_sat:
                        sat = sat_u or sat
                    cur = {"kode": kode, "uraian": uraian, "satuan": sat, "hsp": (d[2] if d and d[2] else h_bulat),
                           "sheet": ws.title.strip(), "baris": judul[3], "tenaga": [], "bahan": [], "alat": [],
                           "catatan": []}
                    key = kode
                    n = 2
                    while key in hasil:  # kode ganda di workbook
                        key = f"{kode}#{n}"
                        n += 1
                    if key != kode:
                        cur["catatan"].append(f"kode {kode} muncul lebih dari sekali di workbook")
                    if beda_sat:
                        cur["catatan"].append(f"satuan di Daftar Harga ({d[1]}) beda dengan uraian analisa "
                                              f"({sat_u}); dipakai satuan uraian")
                    hasil[key] = cur
                    seksi = None
                continue
            if not cur or not kol:
                continue
            iu = kol["uraian"]
            ur = _t(sel[iu]) if iu < len(sel) else ""
            no = _t(sel[iu - 1]) if iu >= 1 and iu - 1 < len(sel) else ""
            u = ur.upper()
            if u.startswith("TENAGA"):
                seksi = "tenaga"
                continue
            if u.startswith("BAHAN"):
                seksi = "bahan"
                continue
            if u.startswith("PERALATAN") or u == "ALAT":
                seksi = "alat"
                continue
            if no.upper() in ("D", "E") or no.upper().startswith("JUMLAH"):
                if no.upper() == "D":
                    seksi = None
                continue
            if no.upper() == "F" or u.startswith("HARGA SATUAN PEKERJAAN"):
                angka = [_num(x) for x in sel if _num(x)]
                if angka and not cur.get("hsp_hitung"):
                    cur["hsp_hitung"] = angka[-1]
                cur, kol, seksi = None, None, None
                continue
            if seksi and ur and not u.startswith("JUMLAH"):
                koef = _num(sel[kol["koef"]]) if kol["koef"] < len(sel) else None
                sat = _t(sel[kol["sat"]]) if "sat" in kol and kol["sat"] < len(sel) else ""
                if koef is None:
                    continue
                cur[seksi].append((ur, sat, koef))
    for a in hasil.values():
        if a.get("hsp") is None and a.get("hsp_hitung"):
            a["hsp"] = round(a["hsp_hitung"], -2)
        if a.get("hsp") and a.get("hsp_hitung") and abs(a["hsp_hitung"] - a["hsp"]) / a["hsp"] > 0.05:
            a["catatan"].append(f"harga di Daftar Harga ({a['hsp']:,.0f}) beda > 5% dari hasil hitung analisa "
                                f"({a['hsp_hitung']:,.0f})")
        if not (a["tenaga"] or a["bahan"] or a["alat"]):
            a["catatan"].append("analisa tanpa komponen tenaga/bahan/alat")
        elif not a["tenaga"]:
            a["catatan"].append("analisa tanpa komponen tenaga")
    return hasil


def simpan_json(data, path):
    with open(path, "w", encoding="utf-8") as f:
        json.dump({"sumber": "AHSP Bidang Cipta Karya — SE Bina Konstruksi No. 30/SE/Dk/2025", "analisa": data}, f,
                  ensure_ascii=False, separators=(",", ":"))


def muat(path):
    """JSON bundel atau workbook .xlsx format AHSP CK -> {kode: analisa}."""
    if not path or not os.path.exists(path):
        return {}
    if path.lower().endswith(".json"):
        with open(path, encoding="utf-8") as f:
            return json.load(f)["analisa"]
    return baca_workbook(path)


def adalah_workbook_ck(path):
    """True bila file .xlsx berformat AHSP Cipta Karya (punya sheet analisa dengan kepala Uraian/Koefisien)."""
    try:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True)
        nama = {n.strip().upper() for n in wb.sheetnames}
        return bool(nama & {"BETON", "PASANGAN DINDING", "PLESTERAN DAN ACIAN", "PEMBONGKARAN", "PENUTUP ATAP"})
    except Exception:
        return False


# ----------------------------------------------------------------- penelusuran item -> analisa
STOP = set("pekerjaan pek pas pasang pasangan pemasangan pembuatan untuk dan dengan yang secara di pada m m2 m3 m1 kg "
           "buah bh ls tebal ke dari atau cara manual baru existing areal area ruangan bangunan gedung 1 x "
           "lapis ditempatkan sementara termasuk kencana tazo merk merek tipe type setara kios lengkap aksesoris "
           "accessories ex eks".split())  # "lama" sengaja tidak di-STOP (cat lama, tembok lama)
FRASA = (("wire mesh", "wiremesh"), ("k 175", "15 mpa"), ("k-175", "15 mpa"), ("k175", "15 mpa"),
         ("k 225", "19,3 mpa"), ("k-225", "19,3 mpa"), ("k 250", "21,7 mpa"), ("k-250", "21,7 mpa"),
         ("no drop", "nodrop"), ("baja ringan", "bajaringan"), ("batu kali", "batukali"), ("batu belah", "batukali"),
         ("kuda-kuda", "kudakuda"), ("kuda kuda", "kudakuda"), ("rolling door", "rollingdoor"))
KATA = {"begesting": "bekisting", "weremesh": "wiremesh", "pengerekon": "kerok", "pengerokan": "kerok",
        "mengerok": "kerok", "listplank": "lisplank", "lisplang": "lisplank", "kalsiplank": "lisplank",
        "spandek": "metal", "spandex": "metal", "pembongkaran": "bongkar", "bongkaran": "bongkar",
        "penggalian": "galian", "urukan": "urug", "urugan": "urug", "timbunan": "urug", "cor": "beton",
        "pengecatan": "cat", "tembok": "dinding", "pembesian": "tulangan", "penulangan": "tulangan",
        "besi": "tulangan", "kruing": "kayu", "plesteran": "plester", "rabatan": "beton", "rabat": "beton", "bubung": "bubungan",
        "nok": "bubungan", "kap": "rangka", "pengikisan": "kerok", "usuk": "usuk", "kaso": "usuk", "plin": "plint", "spesi": "plester"}
# kata kerja/jenis pekerjaan: bila ada di item tetapi tidak ada di analisa -> hampir pasti analisa lain
KUNCI = {"bongkar", "galian", "urug", "cat", "plester", "acian", "bekisting", "tulangan", "beton", "keramik", "plint",
         "kerok", "lisplank", "bubungan", "batako", "bata", "batukali", "bajaringan", "pipa", "pintu", "jendela",
         "plafon", "roster", "seng", "metal", "genteng", "usuk", "reng", "kudakuda", "rabat", "wiremesh", "papan",
         "talang", "kusen", "rollingdoor"}
# kata varian khusus: analisa yang memuatnya hanya dipilih bila item juga menyebutnya
VARIAN = {"artistik", "variasi", "border", "motif", "dekoratif", "ornamen", "ekspose", "expose", "khusus", "tahan",
          "semprot", "mekanis", "jack", "hammer", "pracetak", "prategang", "glazuur", "kodok", "jurai", "limasan",
          "rangkap", "lengkung", "miring", "bertingkat", "laboratorium", "timbal", "anti", "slip", "epoxy",
          "interior", "ekterior", "eksterior"}
SHEET_JAUH = {"LANSEKAP", "JARINGAN LISTRIK", "PERPIPAAN DALAM GEDUNG", "JARINGAN PIPA LUAR GEDUNG", "DRAINASE",
              "JALAN PADA PEMUKIMAN", "PERPIPAAN DAN PROTEKSI KEBAKAR", "SISTEM AIR MINUM", "SISTEM AIR LIMBAH",
              "BETON PRACETAK", "BETON PRATEGANG", "GEOTEKSTIL & GEOMEMBRAN", "STRUTUR RISHA", "SIGNAGE"}


@functools.lru_cache(maxsize=None)
def _kata(s):
    s = " " + _t(s).lower().replace("’", "'") + " "
    for a, b in FRASA:
        s = s.replace(a, b)
    s = re.sub(r"(\d)\s*(sp|pc)\s*:\s*(\d+)\s*(pp|ps)\b", r" \1sp\3pp ", s)  # 1SP : 4 PP / 1pc : 5 ps
    s = re.sub(r"\bc\s*[\.\-]?\s*(\d{2,3})(?:\s*[\.\-x]\s*\d+)*", r" c\1 ", s)          # C.75.75 -> c75
    s = re.sub(r"(\d+)\s*/\s*(\d+)", r"\1x\2", s)                               # 40/40 -> 40x40
    s = re.sub(r"(\d+)(?:,\d+)?\s*mpa", r" fc\1 ", s)                                # 15 MPa -> fc15
    s = re.sub(r"[^a-z0-9,]+", " ", s)
    hasil = []
    for w in s.split():
        w = w.strip(",/")
        w = KATA.get(w, w)
        if w and w not in STOP and not re.fullmatch(r"[a-z]", w):
            hasil.append(w)
    return tuple(hasil)


def skor_nama(item, uraian):
    a, b = set(_kata(item)), set(_kata(uraian))
    if not a or not b:
        return 0.0
    sama = a & b
    w = lambda ws: sum(3.0 if x in KUNCI else 1.5 if len(x) >= 5 else 1.0 for x in ws)  # noqa: E731
    sk = w(sama) / w(a) * 0.75 + w(sama) / w(b) * 0.25
    hilang = (a & KUNCI) - b
    if hilang:  # jenis pekerjaan item tidak ada di analisa
        sk -= (0.1 if (a & KUNCI & b) else 0.25) * len(hilang)
    if konflik_spek(a, b):
        sk -= 0.15
    return max(sk, 0.0)


def _spek(ws):
    """Token spesifikasi per jenis: campuran (1sp4pp), ukuran (40x40), mutu beton (fc15)."""
    hasil = {}
    for w in ws:
        if re.fullmatch(r"\d+sp\d+pp", w):
            hasil.setdefault("campuran", set()).add(w)
        elif re.fullmatch(r"\d+x\d+", w):
            hasil.setdefault("ukuran", set()).add(w)
        elif re.fullmatch(r"fc\d+", w):
            hasil.setdefault("mutu", set()).add(w)
    return hasil


def konflik_spek(a, b):
    """Daftar jenis spesifikasi yang bertentangan (mis. item 1SP:5PP vs analisa 1SP:3PP)."""
    sa, sb = _spek(a), _spek(b)
    return [k for k in sa if k in sb and not (sa[k] & sb[k])]


def telusuri(nama, satuan, harga_rab, data, n=3):
    """Calon analisa untuk item laporan fisik, terurut skor:
    {kode, skor, s_nama, rasio_harga, satuan_cocok, analisa}. Nama = dasar utama, satuan & harga = penguat."""
    sat = norm_sat(satuan)
    calon = []
    sub = nama.split(" - ", 1)[1] if " - " in nama else None   # "Pek. Kolom K1 - Beton Cor ..." -> sub-item
    nilai = []
    for kode, a in data.items():
        sn = skor_nama(nama, a["uraian"])
        if sub:
            sn = max(sn, 0.6 * skor_nama(sub, a["uraian"]) + 0.4 * sn)
        if sn >= 0.25:
            nilai.append((kode, a, sn))
    sn_terbaik = max((x[2] for x in nilai), default=0)
    induk_kata = (set(_kata(nama.split(" - ", 1)[0])) & {"kolom", "balok", "sloof", "ring", "plat", "slab", "tangga",
                                                         "pondasi", "dinding", "lantai"}) if sub else set()
    for kode, a, sn in nilai:
        sc = bool(sat) and norm_sat(a["satuan"]) == sat
        h_a = a.get("hsp_hitung") or a.get("hsp")
        # harga analisa / RAB yang nol, negatif atau bukan angka (rumus rusak di file analisa) diabaikan
        ok = lambda v: isinstance(v, (int, float)) and math.isfinite(v) and v > 0  # noqa: E731
        rasio = (harga_rab / h_a) if ok(harga_rab) and ok(h_a) else None
        s_h = max(0.0, 1.0 - abs(math.log(rasio)) / math.log(2)) if rasio else 0.0
        selisih = min((abs(harga_rab - h) / h for h in (a.get("hsp"), a.get("hsp_hitung")) if ok(h) and ok(harga_rab)),
                      default=9)
        # harga persis (<= 0,5%) = bukti kuat; 0,5-1,5% hanya bila namanya juga termasuk yang terbaik
        harga_sama = selisih <= 0.005 or (selisih <= 0.015 and sn >= sn_terbaik - 0.15)
        skor = sn * 0.65 + (0.15 if sc else -0.15 if sat else 0) + s_h * 0.2
        ka, kb = set(_kata(nama)), set(_kata(a["uraian"]))
        if harga_sama and (ka & kb & KUNCI) and not konflik_spek(ka, kb):
            skor += 0.3  # harga RAB = harga analisa ini dan jenis pekerjaannya sama -> kemungkinan besar sumbernya
        if a["sheet"].upper() in SHEET_JAUH:
            skor -= 0.15
        varian = (set(_kata(a["uraian"])) & VARIAN) - set(_kata(nama))
        if varian - {"interior", "ekterior", "eksterior"}:
            skor -= 0.2 * len(varian - {"interior", "ekterior", "eksterior"})  # mis. keramik ARTISTIK vs keramik biasa
        if a["sheet"].upper() == "PERSIAPAN" and not re.search(r"papan|pagar|direksi|gudang|kantor|bowplank|"
                                                               r"pembersihan|uitzet", nama.lower()):
            skor -= 0.2
        if induk_kata and (induk_kata & set(_kata(a["uraian"]))):
            skor += 0.05  # elemen induk (kolom/balok/sloof) disebut di analisa
        calon.append({"kode": kode, "skor": skor, "s_nama": sn, "rasio_harga": rasio, "satuan_cocok": sc,
                      "harga_sama": harga_sama, "analisa": a})
    calon.sort(key=lambda x: -x["skor"])
    return calon[:n]


def cari_harga(harga_rab, data, toleransi=0.015, nama=None):
    """Analisa (bidang gedung) yang harga satuannya sama dengan harga RAB (±1,5%). Bila `nama` diberikan, hanya
    analisa yang jenis pekerjaannya sama (berbagi kata kunci) — supaya kebetulan harga tidak ikut dicatat."""
    if not harga_rab:
        return []
    kn = set(_kata(nama)) & KUNCI if nama else None
    hasil = []
    for kode, a in data.items():
        if a["sheet"].upper() in SHEET_JAUH:
            continue
        if kn is not None and not (kn & set(_kata(a["uraian"]))):
            continue
        for h in (a.get("hsp"), a.get("hsp_hitung")):
            if h and abs(harga_rab - h) / h <= toleransi:
                hasil.append((abs(harga_rab - h) / h, kode, a))
                break
    return [(k, a) for _, k, a in sorted(hasil, key=lambda x: x[0])[:3]]


def status(c):
    """'Cocok' / 'Perlu dicek' / 'Tidak ditemukan' untuk calon terbaik."""
    if not c:
        return "Tidak ditemukan"
    if c["skor"] >= 0.62 and c["s_nama"] >= 0.5 and c["satuan_cocok"]:
        return "Cocok"
    if c.get("harga_sama") and c["skor"] >= 0.55:
        return "Cocok (harga)"
    if c.get("harga_sama") and c["skor"] >= 0.4:
        return "Perlu dicek"
    if c["skor"] >= 0.45 and c["s_nama"] >= 0.4:
        return "Perlu dicek"
    return "Tidak ditemukan"


# ----------------------------------------------------------------- harga satuan dari sheet RAB laporan fisik
def baca_rab(wbv):
    """[(nama, induk, satuan, volume, harga satuan)] dari sheet RAB laporan fisik: baris dengan
    volume x harga ≈ jumlah. induk = judul sub-item di atasnya (mis. 'Pek. Kolom K1 (15/15)')."""
    nm = next((n for n in wbv.sheetnames if n.strip().upper() in ("RAB", "RAB ADD", "RAB ADDENDUM")), None) or \
        next((n for n in wbv.sheetnames if n.strip().upper().startswith("RAB")), None)
    if not nm:
        return []
    hasil, induk = [], ""
    for row in wbv[nm].iter_rows(values_only=True):
        sel = list(row)
        teks = [(i, _t(v)) for i, v in enumerate(sel) if isinstance(v, str) and _t(v)]
        nama = next((x for i, x in teks if len(x) > 3 and x not in ("-",)), "")
        ok = None
        for i in range(len(sel) - 2):
            v, h, j = (_num(sel[i]), _num(sel[i + 1]), _num(sel[i + 2]))
            if v and h and j and h > 100 and abs(v * h - j) <= max(5.0, 0.01 * j):
                ok = (i, v, h)
                break
        if ok and nama:
            i, v, h = ok
            sat = next((_t(sel[k]) for k in range(i - 1, -1, -1) if isinstance(sel[k], str) and _t(sel[k])), "")
            hasil.append((nama, induk, sat if len(sat) <= 6 else "", v, h))
        elif nama and not any(_num(x) for x in sel[2:] if _num(x)) and len(nama) > 6:
            induk = nama
    return hasil


def harga_item(item, rab, dipakai=None):
    """Harga satuan RAB untuk item Mingguan (nama boleh 'Induk - Sub'). Kembalikan (harga, nama RAB) / (None, '')."""
    dipakai = dipakai if dipakai is not None else set()
    nama = item["nama"]
    induk, _, sub = nama.partition(" - ") if " - " in nama else ("", "", nama)
    sat = norm_sat(item.get("satuan"))
    terbaik, sk_b = None, 0.0
    for k, (rn, ri, rs, rv, rh) in enumerate(rab):
        s = skor_nama(sub, rn)
        s2 = skor_nama(rn, sub)
        sk = min(s, s2) * 0.7 + max(s, s2) * 0.3
        if induk:
            sk = sk * 0.7 + skor_nama(induk, ri) * 0.3
        if rs and sat and norm_sat(rs) != sat:
            sk -= 0.3
        vol = item.get("volume")
        if isinstance(vol, (int, float)) and rv and abs(vol - rv) <= max(0.011, 0.01 * rv):
            sk += 0.15
        if k in dipakai:
            sk -= 0.05
        if sk > sk_b:
            terbaik, sk_b = k, sk
    if terbaik is None or sk_b < 0.55:
        return None, ""
    dipakai.add(terbaik)
    return rab[terbaik][4], rab[terbaik][0]


# ----------------------------------------------------------------- telusur semua item satu paket
NON_FISIK = re.compile(r"\bsmkk\b|keselamatan konstruksi|\bk3\b|dokumentasi|administrasi|mobilisasi", re.I)
NAMA_TENAGA = (("kepala tukang", "Kepala Tukang"), ("mandor", "Mandor"), ("tukang batu", "Tukang Batu"),
               ("tukang besi", "Tukang Besi"), ("tukang kayu", "Tukang Kayu"), ("tukang cat", "Tukang Cat"),
               ("pekerja", "Pekerja"))


def nama_tenaga(n):
    t = _t(n).lower()
    for k, v in NAMA_TENAGA:
        if t.startswith(k):
            return v
    return _t(n).title()


def _rp(x):
    return f"{x:,.0f}".replace(",", ".") if isinstance(x, (int, float)) else "-"


def telusur_paket(wbv, items, data, sumber="AHSP Cipta Karya SE 30/2025 (bawaan)"):
    """items: [{"nama","satuan","volume"}] (unik per nama). Kembalikan {nama: hasil}:
    hasil = {nama, satuan, volume, harga_rab, nama_rab, kode, uraian, sat_analisa, hsp, sheet, status, dipakai,
             sumber, catatan[], tenaga{nama: koef}, bahan[(n, sat, koef)], alat[(n, sat, koef)]}
    dipakai = koefisien analisa dipakai untuk menghitung (status bukan 'Tidak ditemukan' dan satuan cocok)."""
    rab = baca_rab(wbv)
    dip, hasil = set(), {}
    for x in items:
        if x["nama"] in hasil:
            continue
        h, rn = harga_item(x, rab, dip)
        r = {"nama": x["nama"], "satuan": x.get("satuan") or "", "volume": x.get("volume"), "harga_rab": h,
             "nama_rab": rn, "kode": "", "uraian": "", "sat_analisa": "", "hsp": None, "sheet": "",
             "status": "Tidak ditemukan", "dipakai": False, "sumber": sumber, "catatan": [], "tenaga": {},
             "bahan": [], "alat": [], "_calon": []}
        hasil[x["nama"]] = r
        if not rab:
            r["catatan"].append("Sheet RAB tidak ditemukan: penelusuran hanya dari nama.")
        elif h is None:
            r["catatan"].append("Harga satuan item ini tidak ditemukan di sheet RAB (item addendum/CCO?).")
        if NON_FISIK.search(x["nama"]):
            r["status"] = "Non-fisik"
            r["catatan"].append("Item biaya/non-fisik: tidak dihitung tenaga, bahan, alat.")
            continue
        calon = telusuri(x["nama"], r["satuan"], h, data)
        r["_calon"] = calon
        _isi(r, calon[0] if calon else None)
        if calon and len(calon) > 1 and calon[1]["kode"] != calon[0]["kode"] and \
                calon[0]["skor"] - calon[1]["skor"] < 0.03 and r["status"] != "Tidak ditemukan":
            r["catatan"].append(f"Ada analisa lain yang hampir sama kuat: {calon[1]['kode']} "
                                f"({calon[1]['analisa']['uraian'][:70]}).")
        ch = [(k, a) for k, a in cari_harga(h, data, nama=x["nama"]) if k != r["kode"]]
        if ch and r["status"] != "Cocok (harga)":
            k, a = ch[0]
            r["catatan"].append(f"Harga RAB ({_rp(h)}) sama dengan HSP analisa {k} '{a['uraian'][:60]}' "
                                f"({_rp(a.get('hsp'))}) — cek apakah RAB memakai analisa itu.")
        if (r["satuan"] or "").lower() in ("ls", "lumpsum") and r["status"] == "Tidak ditemukan":
            r["catatan"].append("Item lumpsum (Ls): tidak ada analisa per satuan; tenaga dihitung minimum.")
    # item yang belum tertelusur tetapi harga RAB-nya sama persis dengan item lain yang sudah tertelusur
    for r in hasil.values():
        if r["status"] != "Tidak ditemukan" or not r["harga_rab"]:
            continue
        kembar = next((q for q in hasil.values() if q is not r and q["dipakai"] and q["harga_rab"]
                       and abs(q["harga_rab"] - r["harga_rab"]) < 0.5
                       and norm_sat(q["satuan"]) == norm_sat(r["satuan"])), None)
        if kembar:
            a = data.get(kembar["kode"])
            _isi(r, {"kode": kembar["kode"], "analisa": a, "satuan_cocok": True, "skor": 0, "s_nama": 0,
                     "rasio_harga": (r["harga_rab"] / a["hsp"]) if a.get("hsp") else None}, paksa=True)
            r["status"] = "Ikut item lain"
            r["catatan"].append(f"Nama tidak cocok dengan analisa mana pun; harga RAB sama persis dengan item "
                                f"'{kembar['nama'][:50]}' -> ikut analisa {kembar['kode']}.")
    for r in hasil.values():
        r.pop("_calon", None)
        if r["status"] == "Tidak ditemukan" and not any("tidak ada analisa" in c for c in r["catatan"]):
            r["catatan"].insert(0, "Tidak ada analisa yang cocok di AHSP: tenaga dihitung minimum "
                                   "(1 tukang + 1 pekerja), bahan tidak dihitung.")
    return hasil


def _isi(r, c, paksa=False):
    if not c:
        return
    a = c["analisa"]
    st = status(c) if not paksa else "Cocok"
    if st == "Tidak ditemukan":
        if c.get("s_nama", 0) >= 0.3:
            r["catatan"].append(f"Calon terdekat (tidak dipakai): {c['kode']} '{a['uraian'][:70]}'.")
        return
    r.update({"kode": c["kode"], "uraian": a["uraian"], "sat_analisa": a["satuan"], "hsp": a.get("hsp"),
              "sheet": a["sheet"], "status": st})
    if not c["satuan_cocok"] and norm_sat(r["satuan"]) != norm_sat(a["satuan"]):
        r["catatan"].append(f"Satuan item ({r['satuan']}) beda dengan analisa ({a['satuan']}): koefisien TIDAK "
                            "dipakai (bisa salah besar); tenaga dihitung minimum.")
    else:
        r["dipakai"] = True
        tg = {}
        for n, _, k in a["tenaga"]:
            tg[nama_tenaga(n)] = tg.get(nama_tenaga(n), 0.0) + k
        r["tenaga"], r["bahan"], r["alat"] = tg, list(a["bahan"]), list(a["alat"])
        if not tg:
            r["catatan"].append("Analisa tidak punya komponen tenaga.")
    rasio = c.get("rasio_harga")
    if rasio and abs(rasio - 1) > 0.25 and not paksa:
        r["catatan"].append(f"Harga RAB {_rp(r['harga_rab'])} beda {abs(rasio - 1) * 100:.0f}% dari HSP analisa "
                            f"{_rp(a.get('hsp'))} (dasar harga/tahun berbeda?).")
    if st == "Cocok (harga)":
        r["catatan"].append("Dipilih terutama karena harga RAB = HSP analisa ini; nama item berbeda dengan uraian "
                            "analisa — pastikan memang analisa ini yang dipakai.")
    ks = konflik_spek(set(_kata(r["nama"])), set(_kata(a["uraian"])))
    if ks:
        r["catatan"].append("Spesifikasi beda dengan analisa (" + ", ".join(ks) + "): " + a["uraian"][:60])
    for cat in a.get("catatan", []):
        r["catatan"].append("Catatan analisa: " + cat)


if __name__ == "__main__":
    import argparse
    ap = argparse.ArgumentParser(description="Parse workbook AHSP Cipta Karya ke JSON")
    ap.add_argument("xlsx")
    ap.add_argument("--json", default="")
    a = ap.parse_args()
    d = baca_workbook(a.xlsx)
    print(f"{len(d)} analisa terbaca dari {len({x['sheet'] for x in d.values()})} sheet")
    kosong = [k for k, x in d.items() if not (x["tenaga"] or x["bahan"] or x["alat"])]
    print(f"  analisa tanpa komponen: {len(kosong)}")
    if a.json:
        simpan_json(d, a.json)
        print(f"Selesai: {a.json} ({os.path.getsize(a.json) // 1024} KB)")
    sys.exit(0)
