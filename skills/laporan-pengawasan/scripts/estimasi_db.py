#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Database AHSP untuk menu Estimasi RAB: daftar HARGA (upah / bahan / alat) dan ANALISA (koefisien komponen).

Disimpan SEKALI di folder data aplikasi (AppData) dan dipakai semua proyek estimasi; bisa diganti kapan saja
lewat menu Database AHSP (impor ulang / ubah harga). Aplikasi TIDAK membawa isi database apa pun.

Format JSON (database_ahsp.json):
  {"sumber": "...", "diimpor": "YYYY-MM-DD HH:MM",
   "harga":   [{"kode", "kategori" (Upah|Bahan|Alat), "nama", "satuan", "harga", "dipakai"}],   # urut tampilan
   "analisa": [{"kode", "nama", "divisi", "kelompok", "satuan",
                "komponen": [[kode_harga, koefisien, kategori, nama, satuan], ...]}],
   "daerah":  {"<nama daerah>": {kode_harga: harga, ...}}}   # opsional: daftar harga per daerah (menimpa
                                                              # harga dasar; kode yang tidak diisi = harga dasar)

Harga yang berlaku di satu proyek: harga khusus proyek (proyek.json "harga") > harga daerah pilihan proyek
(setting "daerah") > harga dasar database.

Impor dari workbook Excel yang berisi tiga tabel (dikenali dari judul kolom, nama sheet bebas):
  HARGA   : KODE · KATEGORI · NAMA KOMPONEN · SATUAN · HARGA (Rp)
  ANALISA : KODE AHSP · NAMA ANALISA · DIVISI · KELOMPOK · SATUAN
  DETAIL  : KODE AHSP · KODE HARGA · KOMPONEN · KATEGORI · SATUAN · KOEFISIEN
Template kosong bisa dibuat dengan buat_template(); database yang ada bisa diekspor ke format yang sama.
"""
import datetime as dt
import json
import os
import re

NAMA_FILE = "database_ahsp.json"
KATEGORI = ("Upah", "Bahan", "Alat")


def kategori(teks):
    t = str(teks or "").strip().lower()
    if t.startswith(("upah", "tenaga", "pekerja")):
        return "Upah"
    if t.startswith(("alat", "peralatan")):
        return "Alat"
    if t.startswith(("bahan", "material")):
        return "Bahan"
    return "Bahan" if t else ""


def _teks(v):
    return " ".join(str(v).split()) if v is not None else ""


def _angka(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace("Rp", "").replace(" ", "")
    if re.fullmatch(r"-?\d{1,3}(\.\d{3})+(,\d+)?", s):
        s = s.replace(".", "").replace(",", ".")
    else:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def kosong():
    return {"sumber": "", "diimpor": "", "harga": [], "analisa": [], "daerah": {}}


def path_db(folder):
    return os.path.join(folder, NAMA_FILE)


def muat(folder):
    try:
        with open(path_db(folder), encoding="utf-8") as f:
            d = json.load(f)
        d.setdefault("harga", [])
        d.setdefault("analisa", [])
        if not isinstance(d.get("daerah"), dict):
            d["daerah"] = {}
        return d
    except (OSError, ValueError):
        return kosong()


def simpan(folder, db):
    os.makedirs(folder, exist_ok=True)
    tmp = path_db(folder) + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(db, f, ensure_ascii=False, separators=(",", ":"))
    os.replace(tmp, path_db(folder))


# ------------------------------------------------------------------ impor Excel
_KOLOM = {
    "harga": {"kode": ("KODE", "KODE HARGA"), "kategori": ("KATEGORI", "JENIS"),
              "nama": ("NAMA KOMPONEN", "NAMA", "URAIAN", "KOMPONEN"), "satuan": ("SATUAN", "SAT"),
              "harga": ("HARGA (RP)", "HARGA", "HARGA SATUAN (RP)", "HARGA SATUAN")},
    "analisa": {"kode": ("KODE AHSP", "KODE"), "nama": ("NAMA ANALISA", "URAIAN PEKERJAAN", "URAIAN"),
                "divisi": ("DIVISI", "BIDANG"), "kelompok": ("KELOMPOK", "SUB BIDANG"), "satuan": ("SATUAN", "SAT")},
    "detail": {"kode": ("KODE AHSP",), "kode_harga": ("KODE HARGA",), "nama": ("KOMPONEN", "NAMA KOMPONEN"),
               "kategori": ("KATEGORI", "JENIS"), "satuan": ("SATUAN", "SAT"), "koef": ("KOEFISIEN", "KOEF")},
}
_WAJIB = {"harga": ("kode", "nama", "harga"), "analisa": ("kode", "nama", "satuan"),
          "detail": ("kode", "kode_harga", "koef")}


def _cari_kepala(rows, jenis):
    """(indeks baris kepala, {field: kolom}) bila baris itu cocok dengan tabel jenis."""
    for i, r in enumerate(rows[:15]):
        teks = [_teks(v).upper() for v in r]
        peta = {}
        for field, nama in _KOLOM[jenis].items():
            for j, t in enumerate(teks):
                if t in nama and j not in peta.values():
                    peta[field] = j
                    break
        if all(f in peta for f in _WAJIB[jenis]):
            return i, peta
    return None, None


def baca_excel(path, progres=None):
    """Baca workbook berisi tabel HARGA / ANALISA / DETAIL -> dict database (belum disimpan)."""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    calon = {}
    for ws in wb.worksheets:
        rows = [tuple(r) for r in ws.iter_rows(values_only=True)]
        if not rows:
            continue
        for jenis in ("detail", "harga", "analisa"):
            i, peta = _cari_kepala(rows, jenis)
            if i is None:
                continue
            judul = [_teks(v).upper() for v in rows[i]]
            if jenis == "harga" and "KODE AHSP" in judul:
                continue
            if jenis == "analisa" and ("KODE HARGA" in judul or "VOLUME" in judul):
                continue
            skor = (len(peta), sum(1 for r in rows[i + 1:] if any(v not in (None, "") for v in r)))
            if jenis not in calon or skor > calon[jenis][0]:
                calon[jenis] = (skor, ws.title, rows[i + 1:], peta)
    tabel = {k: v[1:] for k, v in calon.items()}
    if progres:
        for k, v in tabel.items():
            progres(f"  tabel {k.upper()} di sheet '{v[0]}'")
    wb.close()
    if "harga" not in tabel and "analisa" not in tabel:
        raise ValueError("Tidak ditemukan tabel HARGA / ANALISA (judul kolom KODE, NAMA, SATUAN, HARGA / KOEFISIEN).")

    def ambil(r, peta, f):
        j = peta.get(f)
        return r[j] if j is not None and j < len(r) else None

    db = kosong()
    db["sumber"] = os.path.basename(path)
    db["diimpor"] = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    if "harga" in tabel:
        _, rows, peta = tabel["harga"]
        lihat = set()
        for r in rows:
            kode = _teks(ambil(r, peta, "kode"))
            nama = _teks(ambil(r, peta, "nama"))
            if not kode or not nama or kode in lihat or kode.upper().startswith("KODE"):
                continue
            lihat.add(kode)
            db["harga"].append({"kode": kode, "kategori": kategori(ambil(r, peta, "kategori")) or
                                _kat_dari_kode(kode), "nama": nama, "satuan": _teks(ambil(r, peta, "satuan")),
                                "harga": _angka(ambil(r, peta, "harga")) or 0.0})
    analisa, urut = {}, []
    if "analisa" in tabel:
        _, rows, peta = tabel["analisa"]
        for r in rows:
            kode = _teks(ambil(r, peta, "kode"))
            nama = _teks(ambil(r, peta, "nama"))
            if not kode or not nama or kode in analisa or kode.upper().startswith("KODE"):
                continue
            analisa[kode] = {"kode": kode, "nama": nama, "divisi": _teks(ambil(r, peta, "divisi")),
                             "kelompok": _teks(ambil(r, peta, "kelompok")), "satuan": _teks(ambil(r, peta, "satuan")),
                             "komponen": []}
            urut.append(kode)
    if "detail" in tabel:
        _, rows, peta = tabel["detail"]
        for r in rows:
            kode = _teks(ambil(r, peta, "kode"))
            kh = _teks(ambil(r, peta, "kode_harga"))
            koef = _angka(ambil(r, peta, "koef"))
            if not kode or not kh or koef is None:
                continue
            if kode not in analisa:
                analisa[kode] = {"kode": kode, "nama": kode, "divisi": "", "kelompok": "", "satuan": "", "komponen": []}
                urut.append(kode)
            analisa[kode]["komponen"].append([kh, koef, kategori(ambil(r, peta, "kategori")) or _kat_dari_kode(kh),
                                              _teks(ambil(r, peta, "nama")), _teks(ambil(r, peta, "satuan"))])
    db["analisa"] = [analisa[k] for k in urut]
    hitung_dipakai(db)
    return db


def _kat_dari_kode(kode):
    k = str(kode or "").upper()
    return {"U": "Upah", "A": "Alat", "M": "Bahan", "B": "Bahan"}.get(k[:1], "")


def hitung_dipakai(db):
    """Jumlah analisa yang memakai tiap komponen harga (kolom 'dipakai'); komponen yang belum ada di HARGA
    ditambahkan (harga 0) supaya bisa diisi."""
    pakai = {}
    info = {}
    for a in db["analisa"]:
        for kh, _, kat, nama, sat in a["komponen"]:
            pakai[kh] = pakai.get(kh, 0) + 1
            info.setdefault(kh, (kat, nama, sat))
    ada = {h["kode"] for h in db["harga"]}
    for kh, (kat, nama, sat) in info.items():
        if kh not in ada and not str(kh).startswith("→"):  # '→kode' = rujukan analisa lain, bukan harga
            db["harga"].append({"kode": kh, "kategori": kat or _kat_dari_kode(kh), "nama": nama or kh,
                                "satuan": sat, "harga": 0.0})
    for h in db["harga"]:
        h["dipakai"] = pakai.get(h["kode"], 0)


def gabung_harga(db, baru):
    """Ambil HARGA saja dari database lain (mis. daftar harga daerah baru); analisa tetap. -> jumlah diperbarui."""
    peta = {h["kode"]: h for h in db["harga"]}
    n = 0
    for h in baru["harga"]:
        if h["kode"] in peta:
            if h.get("harga"):
                peta[h["kode"]]["harga"] = h["harga"]
                n += 1
        else:
            db["harga"].append(dict(h))
            n += 1
    hitung_dipakai(db)
    return n


# ------------------------------------------------------------------ ekspor / template
def tulis_excel(db, path):
    """Tulis database ke workbook 3 sheet (HARGA, ANALISA, DETAIL) — format yang sama dengan impor."""
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = openpyxl.Workbook()
    kepala = Font(bold=True, color="FFFFFF")
    isi = PatternFill("solid", fgColor="1F3864")
    kuning = PatternFill("solid", fgColor="FFF2CC")

    def lembar(ws, judul, kolom, lebar, baris):
        ws.append([judul])
        ws["A1"].font = Font(bold=True, size=13)
        ws.append([])
        ws.append(kolom)
        for c in ws[3]:
            c.font, c.fill = kepala, isi
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for i, w in enumerate(lebar):
            ws.column_dimensions[chr(65 + i)].width = w
        for r in baris:
            ws.append(r)
        ws.freeze_panes = "A4"

    ws = wb.active
    ws.title = "HARGA"
    lembar(ws, "HARGA UPAH, BAHAN & ALAT (isi kolom HARGA sesuai daerah)",
           ["KODE", "KATEGORI", "NAMA KOMPONEN", "SATUAN", "HARGA (Rp)", "DIPAKAI DI"], [10, 10, 60, 10, 16, 12],
           [[h["kode"], h["kategori"], h["nama"], h["satuan"], h.get("harga") or None, h.get("dipakai", 0)]
            for h in db["harga"]])
    for r in ws.iter_rows(min_row=4, min_col=5, max_col=5):
        r[0].number_format = "#,##0"
        r[0].fill = kuning
    lembar(wb.create_sheet("ANALISA"), "DAFTAR ANALISA (AHSP)",
           ["KODE AHSP", "NAMA ANALISA", "DIVISI", "KELOMPOK", "SATUAN"], [14, 80, 30, 24, 10],
           [[a["kode"], a["nama"], a.get("divisi", ""), a.get("kelompok", ""), a.get("satuan", "")]
            for a in db["analisa"]])
    lembar(wb.create_sheet("DETAIL"), "KOEFISIEN KOMPONEN TIAP ANALISA",
           ["KODE AHSP", "KODE HARGA", "KOMPONEN", "KATEGORI", "SATUAN", "KOEFISIEN"], [14, 12, 50, 10, 10, 12],
           [[a["kode"], k[0], k[3], k[2], k[4], k[1]] for a in db["analisa"] for k in a["komponen"]])
    wb.save(path)
    return path


def buat_template(path):
    """Template kosong (judul kolom + 1 contoh baris tiap tabel) untuk diisi sendiri."""
    db = kosong()
    db["harga"] = [{"kode": "U0001", "kategori": "Upah", "nama": "Pekerja", "satuan": "OH", "harga": 0, "dipakai": 1},
                   {"kode": "M0001", "kategori": "Bahan", "nama": "Semen Portland", "satuan": "kg", "harga": 0,
                    "dipakai": 1}]
    db["analisa"] = [{"kode": "1.1.1", "nama": "Contoh analisa (hapus baris ini)", "divisi": "PEKERJAAN PERSIAPAN",
                      "kelompok": "Persiapan", "satuan": "m2",
                      "komponen": [["U0001", 0.1, "Upah", "Pekerja", "OH"],
                                   ["M0001", 1.0, "Bahan", "Semen Portland", "kg"]]}]
    return tulis_excel(db, path)


def baca_proyek_excel(path):
    """Isian proyek dari workbook estimasi berformat SETTING / RAB / JADWAL / PROGRES (mis. file lama yang sudah
    diisi) -> dict proyek {setting, rab, jadwal, progres}. Hanya ISIAN yang diambil; angka dihitung ulang."""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    pr = {"setting": {}, "rab": [], "jadwal": {}, "progres": {}}
    if "SETTING" in wb.sheetnames:
        ws = wb["SETTING"]
        lab = {}
        for r in ws.iter_rows(min_row=1, max_row=ws.max_row):
            if r[0].value and len(r) > 1:
                lab[_teks(r[0].value).lower()] = (r[1].value, r[0].row)
        peta = {"nama proyek": "nama", "lokasi / kabupaten-kota": "lokasi", "pemilik / owner": "pemilik",
                "konsultan / kontraktor": "pelaksana", "tahun anggaran": "tahun", "ppn (%)": "ppn",
                "overhead & profit (%)": "oh", "pembulatan harga satuan (rp)": "bulat", "mata uang": "mata_uang",
                "nomor dokumen / kontrak": "nodok", "sumber dana": "dana", "jenis proyek": "jenis",
                "kota & tanggal dokumen": "kota_tgl"}
        st = pr["setting"]
        for k, f in peta.items():
            if k in lab and lab[k][0] is not None:
                st[f] = lab[k][0] if f in ("ppn", "oh", "bulat") else _teks(lab[k][0])
        rap = {"faktor biaya upah (%)": "fupah", "faktor biaya bahan (%)": "fbahan", "faktor biaya alat (%)": "falat",
               "faktor biaya lain / subkon (%)": "flain", "overhead pelaksanaan (%)": "ohp",
               "cadangan risiko (%)": "risk", "target margin minimum (%)": "target"}
        st["rap"] = {f: float(lab[k][0]) for k, f in rap.items() if k in lab and isinstance(lab[k][0], (int, float))}
        jd = {}
        if "tanggal mulai pelaksanaan" in lab and lab["tanggal mulai pelaksanaan"][0]:
            v = lab["tanggal mulai pelaksanaan"][0]
            jd["mulai"] = v.strftime("%Y-%m-%d") if hasattr(v, "strftime") else _teks(v)
        if "satuan periode" in lab and lab["satuan periode"][0]:
            jd["unit"] = _teks(lab["satuan periode"][0])
        for k, (v, _) in lab.items():
            if k.startswith("jumlah periode") and isinstance(v, (int, float)):
                jd["periode"] = int(v)
        st["jadwal"] = jd
        peng = []
        for r in ws.iter_rows(min_row=1, max_row=ws.max_row):
            if _teks(r[0].value).lower().startswith("pihak ") and len(r) >= 6:
                peng.append({"tampil": _teks(r[1].value).upper() == "YA", "jabatan": _teks(r[2].value),
                             "nama": _teks(r[3].value), "instansi": _teks(r[4].value), "nip": _teks(r[5].value)})
        if peng:
            st["pengesahan"] = peng[:6]
    if "RAB" in wb.sheetnames:
        ws = wb["RAB"]
        kepala = None
        for r in ws.iter_rows(min_row=1, max_row=20):
            t = [_teks(c.value).upper() for c in r]
            if "URAIAN PEKERJAAN" in t and "VOLUME" in t:
                kepala = (r[0].row, {n: i for i, n in enumerate(t)})
                break
        if kepala:
            baris, kol = kepala
            ku, kk, kv = kol["URAIAN PEKERJAAN"], kol.get("KODE AHSP"), kol["VOLUME"]
            km = next((i for n, i in kol.items() if n.startswith("HARGA MANUAL")), None)
            for r in ws.iter_rows(min_row=baris + 1, max_row=ws.max_row, values_only=True):
                ur = _teks(r[ku]) if ku < len(r) else ""
                if ur.startswith("(") and ur.endswith(")") and len(ur) <= 4:
                    continue
                if any(_teks(v).upper() in ("JUMLAH", "TOTAL") for v in r[:3]) or ur.upper().startswith("PPN"):
                    break
                kode = _teks(r[kk]) if kk is not None and kk < len(r) else ""
                vol = r[kv] if kv < len(r) else None
                man = r[km] if km is not None and km < len(r) else None
                if not ur and not kode and man in (None, ""):
                    continue
                pr["rab"].append({"uraian": ur, "kode": kode, "volume": vol if vol not in ("",) else None,
                                  "manual": man if man not in ("",) else None})
    for nama in ("JADWAL", "PROGRES"):
        if nama not in wb.sheetnames:
            continue
        ws = wb[nama]
        kepala = None
        for r in ws.iter_rows(min_row=1, max_row=20):
            t = [_teks(c.value).upper() for c in r]
            if "KELOMPOK PEKERJAAN" in t:
                kepala = (r[0].row, t)
                break
        if not kepala:
            continue
        baris, t = kepala
        kn = t.index("KELOMPOK PEKERJAAN")
        if nama == "JADWAL" and "MULAI" in t and "DURASI" in t:
            km, kd = t.index("MULAI"), t.index("DURASI")
            for r in ws.iter_rows(min_row=baris + 2, max_row=ws.max_row, values_only=True):
                n = _teks(r[kn])
                if not n or n.upper().startswith(("RENCANA", "KUMULATIF")):
                    break
                if r[km] not in (None, "") or r[kd] not in (None, ""):
                    pr["jadwal"][n] = {"mulai": r[km], "durasi": r[kd]}
        if nama == "PROGRES" and "DEVIASI" in t:
            k0 = t.index("DEVIASI") + 1
            for r in ws.iter_rows(min_row=baris + 2, max_row=ws.max_row, values_only=True):
                n = _teks(r[kn])
                if not n or n.upper().startswith(("RENCANA", "REALISASI", "KUMULATIF")):
                    break
                isi = {}
                for p in range(1, 25):
                    v = r[k0 + p - 1] if k0 + p - 1 < len(r) else None
                    if isinstance(v, (int, float)):
                        isi[str(p)] = round(v * 100, 4)
                if isi:
                    pr["progres"][n] = isi
    return pr


# ------------------------------------------------------------------ ubah isi database (editor aplikasi)
AWALAN_HARGA = {"Upah": "U", "Bahan": "M", "Alat": "A"}


def kode_harga_baru(db, kategori):
    """Kode komponen harga baru yang belum dipakai: U9001 / M9001 / A9001, ..."""
    a = AWALAN_HARGA.get(kategori, "M")
    ada = {h["kode"] for h in db.get("harga", [])}
    n = 9001
    while f"{a}{n}" in ada:
        n += 1
    return f"{a}{n}"


def kode_analisa_baru(db, awalan="X"):
    """Kode analisa buatan sendiri yang belum dipakai: X.1, X.2, ..."""
    ada = {a["kode"] for a in db.get("analisa", [])}
    n = 1
    while f"{awalan}.{n}" in ada:
        n += 1
    return f"{awalan}.{n}"


def simpan_analisa(db, analisa, kode_lama=None):
    """Tambah / ganti satu analisa (dict lengkap). kode_lama: kode sebelum diubah (None = analisa baru).
    Analisa yang dibuat / diubah di aplikasi ditandai 'buatan' supaya tidak hilang saat database diimpor ulang."""
    analisa = dict(analisa)
    analisa["buatan"] = True
    daftar = db.setdefault("analisa", [])
    cari = kode_lama if kode_lama is not None else analisa["kode"]
    for i, a in enumerate(daftar):
        if a["kode"] == cari:
            daftar[i] = analisa
            break
    else:
        daftar.append(analisa)
    hitung_dipakai(db)


def ganti_rujukan_analisa(db, lama, baru):
    """Kode analisa diganti: komponen '→lama' di analisa lain ikut menjadi '→baru'. -> jumlah komponen diubah."""
    n = 0
    for a in db.get("analisa", []):
        for k in a.get("komponen", []):
            if k and k[0] == "→" + lama:
                k[0] = "→" + baru
                n += 1
    return n


def ganti_kode_rab(proyek, lama, baru):
    """Baris RAB satu proyek (dict proyek.json) yang memakai kode lama diganti ke kode baru. -> jumlah baris."""
    n = 0
    for b in (proyek or {}).get("rab", []):
        if b.get("kode") == lama:
            b["kode"] = baru
            n += 1
    return n


def hapus_analisa(db, kode):
    db["analisa"] = [a for a in db.get("analisa", []) if a["kode"] != kode]
    hitung_dipakai(db)


def pemakai_harga(db, kode):
    """Kode analisa yang memakai komponen harga ini."""
    return [a["kode"] for a in db.get("analisa", []) if any(k[0] == kode for k in a["komponen"])]


def pertahankan_isian(lama, baru, harga=True):
    """Saat database diimpor ulang: bawa analisa & komponen buatan/ubahan pengguna, dan (bila harga=True) harga
    yang sudah diisi di database lama untuk kode yang sama. -> (n_analisa, n_harga)."""
    n_a = n_h = 0
    kode_baru = {a["kode"]: i for i, a in enumerate(baru["analisa"])}
    for a in lama.get("analisa", []):
        if a.get("buatan"):
            if a["kode"] in kode_baru:
                baru["analisa"][kode_baru[a["kode"]]] = a
            else:
                baru["analisa"].append(a)
            n_a += 1
    peta = {h["kode"]: h for h in baru["harga"]}
    for h in lama.get("harga", []):
        if h["kode"] not in peta:
            if h.get("buatan"):
                baru["harga"].append(dict(h))
                n_h += 1
        elif harga and h.get("harga") and not peta[h["kode"]].get("harga"):
            peta[h["kode"]]["harga"] = h["harga"]
            n_h += 1
    for nama, isi in (lama.get("daerah") or {}).items():  # daftar harga daerah selalu dibawa
        baru.setdefault("daerah", {}).setdefault(nama, {}).update(isi)
    hitung_dipakai(baru)
    return n_a, n_h


# ------------------------------------------------------------------ harga per daerah
def daftar_daerah(db):
    return sorted((db.get("daerah") or {}).keys(), key=str.lower)


def daerah_baru(db, nama, salin_dari=None):
    """Buat daftar harga daerah (kosong = semua ikut harga dasar, atau salinan daerah lain). -> nama / None."""
    nama = " ".join(str(nama or "").split())
    dd = db.setdefault("daerah", {})
    if not nama or nama in dd:
        return None
    dd[nama] = dict(dd.get(salin_dari) or {})
    return nama


def ganti_nama_daerah(db, lama, baru):
    baru = " ".join(str(baru or "").split())
    dd = db.setdefault("daerah", {})
    if not baru or lama not in dd or (baru in dd and baru != lama):
        return False
    dd[baru] = dd.pop(lama)
    return True


def hapus_daerah(db, nama):
    return (db.get("daerah") or {}).pop(nama, None) is not None


def set_harga_daerah(db, nama, kode, harga):
    """harga None / '' = hapus (kembali ke harga dasar)."""
    isi = db.setdefault("daerah", {}).setdefault(nama, {})
    if harga in (None, ""):
        isi.pop(kode, None)
    else:
        isi[kode] = float(harga)


def gabung_harga_daerah(db, nama, baru):
    """Impor HARGA dari workbook lain ke daftar harga daerah (hanya kode yang sudah ada & berharga)."""
    ada = {h["kode"] for h in db["harga"]}
    isi = db.setdefault("daerah", {}).setdefault(nama, {})
    n = 0
    for h in baru.get("harga", []):
        if h["kode"] in ada and h.get("harga"):
            isi[h["kode"]] = float(h["harga"])
            n += 1
    return n


def peta_harga(db, daerah="", khusus=None):
    """{kode: (harga berlaku, sumber 'dasar'|'daerah'|'proyek')} untuk satu proyek."""
    hasil = {h["kode"]: (float(h.get("harga") or 0), "dasar") for h in db.get("harga", [])}
    for k, v in ((db.get("daerah") or {}).get(daerah) or {}).items():
        if k in hasil:
            hasil[k] = (float(v), "daerah")
    for k, v in (khusus or {}).items():
        if k in hasil and v not in (None, ""):
            hasil[k] = (float(v), "proyek")
    return hasil


def ringkas(db):
    n_h = len(db.get("harga", []))
    n_kosong = sum(1 for h in db.get("harga", []) if h.get("dipakai") and not h.get("harga"))
    return {"analisa": len(db.get("analisa", [])), "harga": n_h, "tanpa_harga": n_kosong,
            "buatan": sum(1 for a in db.get("analisa", []) if a.get("buatan")),
            "daerah": len(db.get("daerah") or {}),
            "sumber": db.get("sumber", ""), "diimpor": db.get("diimpor", "")}


if __name__ == "__main__":
    import sys
    if len(sys.argv) < 2:
        sys.exit("pakai: estimasi_db.py WORKBOOK.xlsx [--json keluar.json]")
    d = baca_excel(sys.argv[1], print)
    print(ringkas(d))
    if "--json" in sys.argv:
        with open(sys.argv[sys.argv.index("--json") + 1], "w", encoding="utf-8") as f:
            json.dump(d, f, ensure_ascii=False)
