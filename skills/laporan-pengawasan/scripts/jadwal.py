#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Jadwal pelaksanaan (time schedule) & kurva S rencana dari MC-0.

- minggu_kalender(): minggu Senin–Minggu kalender. Minggu I = tgl mulai (SPMK) s/d hari Minggu pertama
  (bisa < 7 hari), minggu terakhir s/d akhir kontrak (tgl mulai + waktu - 1).
- tahap(): tahap kerja item dari namanya (persiapan, bongkar, tanah, pondasi, struktur, dinding, rangka atap,
  penutup atap, kusen, plafon, plester, lantai, instalasi, cat, akhir).
- susun(): jadwal otomatis meniru pola kurva S buatan pengawas:
    * persiapan di minggu 1 (SMKK/K3 2 minggu), pembersihan akhir di minggu terakhir;
    * tiap bangunan (grup RAB) dikerjakan urut tahap, bangunan berikutnya mulai beberapa minggu kemudian
      (tumpang-tindih) dan semuanya selesai di akhir kontrak;
    * rentang bangunan dibagi ke tahap-tahapnya (bersambung, tanpa minggu kosong), panjang jendela tahap
      sebanding campuran bobot & jumlah item; item kecil 1 minggu disebar di jendelanya, item dominan
      (>= 50 % bobot tahapnya) mengisi seluruh jendela.
- bagi(): bobot item dibagi rata ke minggu-minggunya (3 desimal, sisa pembulatan ke minggu terakhir).

CLI:  python jadwal.py MC0.xlsx [--sheet "MC O"] [--mulai 2026-06-05 --waktu 90]
"""
import datetime as dt
import math
import re

ROMAWI = ["", "I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII", "XIII", "XIV", "XV",
          "XVI", "XVII", "XVIII", "XIX", "XX", "XXI", "XXII", "XXIII", "XXIV", "XXV", "XXVI", "XXVII", "XXVIII",
          "XXIX", "XXX"]

# urutan pelaksanaan (indeks = urutan di lapangan)
TAHAP = ("persiapan", "bongkar", "tanah", "pondasi", "struktur", "dinding", "rangka atap", "penutup atap",
         "kusen", "plafon", "plester", "lantai", "instalasi", "cat", "akhir")

# urutan PENCOCOKAN (yang lebih khusus dulu): mis. "Pengecatan Kolom" = cat, bukan struktur
_POLA = (
    ("akhir", r"PEMBERSIHAN AKHIR|DEMOBILISASI|SERAH TERIMA|AS ?BUILT"),
    ("persiapan", r"PERSIAPAN|PAPAN NAMA|DIREKSI ?KEET|MOBILISASI|BOUWPLANK|PENGUKURAN|SMKK|\bK3\b|P3K|\bAPD\b|"
                  r"RAMBU|ROMPI|HELM|SEPATU|PAGAR SEMENTARA|AIR KERJA|LISTRIK KERJA|DOKUMENTASI|ADMINISTRASI|"
                  r"ASURANSI|GUDANG|LOS KERJA|PEMBERSIHAN LOKASI|PEMBERSIHAN LAHAN"),
    ("bongkar", r"BONGKAR|PEMBONGKARAN|STRIPPING|BOBOK"),
    ("cat", r"\bCAT\b|PENGECATAN|PELITUR|POLITUR|COATING|\bMENI\b|VERNIS|WATER ?PROOF|PLAMIR|NO ?DROP"),
    ("plester", r"PLESTER|ACIAN|BENANGAN|SPONENGAN"),
    ("instalasi", r"INSTALASI|LISTRIK|LAMPU|STOP ?KONTAK|SAKLAR|\bPIPA|AIR BERSIH|AIR KOTOR|SANITAIR|KLOSET|"
                  r"CLOSET|WASTAFEL|\bKRAN|SEPTIC|SEPTIK|RESAPAN|\bMCB|PANEL|KABEL|\bTITIK|FLOOR ?DRAIN|SHOWER|"
                  r"PENANGKAL PETIR|TANDON"),
    ("kusen", r"KUSEN|PINTU|JENDELA|VENTILASI|BOUVENLICHT|BOVENLIGHT|\bKACA|ENGSEL|KUNCI|GRENDEL|\bJARO|"
              r"DAUN|HANDLE|TERALIS|RAILING|\bKAWAT"),
    ("plafon", r"PLAFON|PLAFOND|PLAPON|LIST PROFIL|LIS PROFIL|HOLLOW|GYPSUM|GIPSUM"),
    ("lantai", r"KERAMIK|GRANIT|RABATAN|PAVING|PLINT|TEGEL|LANTAI|CONBLOCK|ROLLAG"),
    ("penutup atap", r"GENTENG|GENTENG|SPANDEK|SPANDEX|\bSENG\b|BUBUNGAN|TALANG|LISTPLANK|LISPLANK|LIST PLANK|"
                     r"MURDA|CELEDU|PENUTUP ATAP|ATAP SENG|ATAP GENTENG|ATAP SPANDEK|ONDULINE|ASBES|POLYCARBONATE|"
                     r"\bALANG|LISTPLANG"),
    ("rangka atap", r"KUDA|RANGKA ATAP|\bKAP\b|BAJA RINGAN|GORDING|USUK|\bRENG\b|\bNOK\b|JURAI|RANGKA"),
    ("tanah", r"GALIAN|URUGAN|URUG|TIMBUNAN|PEMADATAN|LANTAI KERJA|\bTANAH"),
    ("pondasi", r"PONDASI|FONDASI|FOOT ?PLAT|SLOOF|SLOF|PANCANG|BORE ?PILE|STROUS|BATU KALI|AANSTAMPING"),
    ("struktur", r"KOLOM|BALOK|\bRING\b|RINGBALK|\bPLAT\b|PLAT LANTAI|BETON|BEKISTING|PEMBESIAN|\bBESI\b|"
                 r"\bCOR\b|TANGGA|\bDAK\b|STRUKTUR|\bFC\b|K-?\d{3}"),
    ("dinding", r"PASANGAN|\bBATA\b|BATAKO|HEBEL|DINDING|BATU CANDI|\bPARAS|KARANG|SIMBAR|ORNAMEN|PAGAR|"
                r"TEMBOK|ROSTER|ANGKUR"),
)
_RE = [(t, re.compile(p)) for t, p in _POLA]


def tahap(nama, cadangan=None):
    """Tahap kerja dari nama item (atau nama induk/sub-grup bila item tidak dikenali)."""
    t = " ".join(str(nama or "").upper().split())
    for k, rx in _RE:
        if rx.search(t):
            return k
    return cadangan


# ----------------------------------------------------------------- kalender
def ke_tanggal(v):
    """Terima date/datetime/serial Excel/teks 'dd/mm/yyyy', 'yyyy-mm-dd', '5 Juni 2026'."""
    if v in (None, ""):
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)):
        return (dt.datetime(1899, 12, 30) + dt.timedelta(days=float(v))).date() if v > 1000 else None
    t = str(v).strip()
    if re.match(r"\d{4}-\d{2}-\d{2}[T ]", t):  # ISO dengan jam (datetime.isoformat())
        t = t[:10]
    for f in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%d.%m.%Y", "%d/%m/%y"):
        try:
            return dt.datetime.strptime(t, f).date()
        except ValueError:
            pass
    bulan = {"JAN": 1, "FEB": 2, "PEB": 2, "MAR": 3, "APR": 4, "MEI": 5, "MAY": 5, "JUN": 6, "JUL": 7, "AGU": 8,
             "AGS": 8, "AUG": 8, "SEP": 9, "OKT": 10, "OCT": 10, "NOP": 11, "NOV": 11, "DES": 12, "DEC": 12}
    m = re.match(r"(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})", t)
    if m and m.group(2)[:3].upper() in bulan:
        return dt.date(int(m.group(3)), bulan[m.group(2)[:3].upper()], int(m.group(1)))
    return None


def minggu_kalender(mulai, hari):
    """[(no, tgl_awal, tgl_akhir)] minggu Senin–Minggu dari tgl mulai selama `hari` hari kalender."""
    mulai = ke_tanggal(mulai)
    hari = int(hari)
    if not mulai or hari <= 0:
        return []
    akhir = mulai + dt.timedelta(days=hari - 1)
    hasil, a = [], mulai
    while a <= akhir:
        b = min(a + dt.timedelta(days=6 - a.weekday()), akhir)  # sampai hari Minggu
        hasil.append((len(hasil) + 1, a, b))
        a = b + dt.timedelta(days=1)
    return hasil


# ----------------------------------------------------------------- baris jadwal dari MC-0 / RAB
POLA_GRUP = re.compile(r"(?:[IVXLC]+|[A-Z])\.?")                 # I, II., A, B.  (nomor grup dari RAB)
POLA_SUBGRUP = re.compile(r"(?:[IVXLC]+|[A-Z])\.\d+\.?")          # I.1, A.2.


def jenis_nomor(no):
    """'grup' / 'subgrup' dari teks nomor (format RAB asal: Romawi atau huruf), selain itu None."""
    no = (no or "").strip()
    if POLA_SUBGRUP.fullmatch(no):
        return "subgrup"
    if POLA_GRUP.fullmatch(no):
        return "grup"
    return None


def dengan_pemisah(baris, ikut_baris=False, lewati=()):
    """Sisipkan 1 baris kosong sebelum tiap kepala grup (kecuali yang pertama): pemisah antar pekerjaan.
    ikut_baris=True (sumber = sheet laporan lain, tiap baris punya 'r'): susunan baris kosong meniru sumber persis —
    tiap baris kosong di antara dua baris sumber jadi baris kosong juga (TS meniru MC-0, Mingguan / Real Pel meniru
    TS), seperti rumus '=' baris demi baris. lewati = baris sumber tersembunyi (tidak dihitung sebagai kosong)."""
    if ikut_baris and baris and all(b.get("r") for b in baris):
        lewati = set(lewati or ())
        hasil = []
        for i, b in enumerate(baris):
            if i:
                n = sum(1 for r in range(baris[i - 1]["r"] + 1, b["r"]) if r not in lewati)
                hasil += [{"jenis": "kosong"} for _ in range(min(n, 5))]
            hasil.append(b)
        return hasil
    hasil = []
    for b in baris:
        if b.get("jenis") == "grup" and hasil:
            hasil.append({"jenis": "kosong"})
        hasil.append(b)
    return hasil


def bobot_mc0(path, sheet):
    """Kolom bobot di sheet MC-0 (template: V = ROUND(U,3), boleh diisi manual): kolom di kanan tabel yang
    totalnya (baris REAL COST) = 100; bila ada beberapa (U & V), yang paling kanan. -> (kolom, {baris: bobot})."""
    import openpyxl
    try:
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        ws = wb[sheet]
        rows = list(ws.iter_rows(min_row=1, max_row=min(ws.max_row or 2000, 2000), max_col=30, values_only=True))
    except Exception:  # noqa: BLE001
        return None, {}
    r_rc = next((i for i, row in enumerate(rows) if len(row) > 5 and
                 str(row[5] or "").strip().upper().startswith("REAL COST")), None)
    if r_rc is None:
        return None, {}
    calon = [c for c in range(18, 30) if c < len(rows[r_rc]) and isinstance(rows[r_rc][c], (int, float))
             and abs(rows[r_rc][c] - 100) < 0.5]
    if not calon:
        return None, {}
    c = max(calon)
    nilai = {}
    for i in range(r_rc):
        v = rows[i][c] if c < len(rows[i]) else None
        if isinstance(v, (int, float)):
            nilai[i + 1] = v
    return c + 1, nilai


def sumber_rab(rab):
    """Sheet & kolom sumber (hasil baca_rab) untuk rumus link: {'sheet', 'kol': {no, uraian, sat, vol, harga}}."""
    k = rab.get("kepala") or {}
    hasil = {"sheet": rab.get("sheet"), "path": rab.get("path"), "sembunyi": rab.get("r_tersembunyi") or [],
             "kol": {x: k[x] for x in ("no", "uraian", "sat", "vol", "harga") if k.get(x)}}
    kol, _ = bobot_mc0(rab.get("path"), rab.get("sheet")) if rab.get("path") else (None, {})
    if kol:
        hasil["kol"]["bobot"] = kol
    return hasil


def _no(b, cadangan):
    """Nomor dari RAB / MC-0 masukan apa adanya; nomor buatan hanya bila sel nomor kosong."""
    no = " ".join(str(b.get("no") or "").split())
    return no or cadangan


def bobot_bulat(nilai, desimal=3):
    """Bobot % (dibulatkan `desimal`) dari daftar nilai, totalnya TEPAT 100: dibulatkan biasa dulu, lalu selisih total
    dibagi +/-0,001 ke item yang selisih pembulatannya paling dekat 0,0005 (metode sisa terbesar; sama dengan
    rumus kolom bobot MC-0)."""
    tot = sum(nilai)
    if not tot:
        return [0.0] * len(nilai)
    q = 10 ** desimal
    persis = [v / tot * 100 for v in nilai]
    bulat = [round(p, desimal) for p in persis]
    langkah = round((100 - sum(bulat)) * q)
    if langkah:
        selisih = [b - p for b, p in zip(bulat, persis)]  # negatif = dibulatkan ke bawah
        urut = sorted(range(len(nilai)), key=lambda i: (selisih[i], i), reverse=langkah < 0)
        for i in urut[:abs(langkah)]:
            bulat[i] += (1 if langkah > 0 else -1) / q
    return [round(b, desimal) for b in bulat]


def baris_dari_rab(rab):
    """Baris time schedule dari hasil baca_rab.baca() sheet MC-0/RAB:
    [{jenis, no, uraian, sat, vol, jumlah, bobot, grup, tahap}] (grup = indeks bangunan, 0 = persiapan/umum)."""
    hasil, g, sg, n_item = [], 0, 0, 0
    grup_nama, konteks = "", None
    for b in rab["baris"]:
        j = b["jenis"]
        if j == "grup":
            g += 1
            sg, n_item, konteks = 0, 0, tahap(b["uraian"])
            grup_nama = b["uraian"]
            hasil.append({"jenis": "grup", "no": _no(b, ROMAWI[g] if g < len(ROMAWI) else str(g)),
                          "uraian": b["uraian"],
                          "grup": g, "r": b.get("r")})
        elif j == "subgrup":
            sg += 1
            n_item = 0
            konteks = tahap(b["uraian"], tahap(grup_nama))
            hasil.append({"jenis": "subgrup", "no": _no(b, f"{ROMAWI[g] if g else ''}.{sg}"),
                          "uraian": b["uraian"],
                          "grup": g, "r": b.get("r")})
        elif j == "induk":
            n_item += 1
            konteks = tahap(b["uraian"], konteks)
            hasil.append({"jenis": "induk", "no": _no(b, str(n_item)), "uraian": b["uraian"], "grup": g,
                          "tahap": konteks, "r": b.get("r")})
        elif j in ("item", "subitem"):
            if j == "item":
                n_item += 1
            t = tahap(b["uraian"], konteks)
            hasil.append({"jenis": j, "no": _no(b, str(n_item)) if j == "item" else "-", "uraian": b["uraian"],
                          "sat": b.get("sat"), "vol": b.get("vol"), "harga": b.get("harga"),
                          "jumlah": b.get("jumlah") if b.get("jumlah") is not None else
                          (b.get("vol") or 0) * (b.get("harga") or 0), "grup": g, "tahap": t, "r": b.get("r")})
            if j == "item":
                konteks = t if t else konteks
    total = sum(x["jumlah"] or 0 for x in hasil if x["jenis"] in ("item", "subitem"))
    items = [x for x in hasil if x["jenis"] in ("item", "subitem")]
    # bobot dari MC-0 (kolom bobot yang dibulatkan / diisi manual pengguna) bila ada; selain itu dihitung
    _, bobot_mc = bobot_mc0(rab.get("path"), rab.get("sheet")) if rab.get("path") else (None, {})
    pakai_mc = bool(bobot_mc) and all(x.get("r") in bobot_mc or not x.get("jumlah") for x in items)
    if pakai_mc:
        for x in items:
            x["bobot"] = round(bobot_mc.get(x.get("r"), 0) or 0, 6)
    else:
        for x, bb in zip(items, bobot_bulat([x["jumlah"] or 0 for x in items]) if total else [0.0] * len(items)):
            x["bobot"] = bb
    for x in items:
        x["tahap"] = x.get("tahap") or "struktur"
    # grup persiapan (mis. "PEKERJAAN PERSIAPAN") bukan bangunan
    for x in hasil:
        if x["jenis"] == "grup" and tahap(x["uraian"]) == "persiapan":
            for y in hasil:
                if y.get("grup") == x["grup"] and y["jenis"] in ("item", "subitem"):
                    y["tahap"] = "persiapan" if y["tahap"] not in ("akhir",) else y["tahap"]
    return hasil


def durasi(bobot, n_minggu, aturan=None):
    """Lama item (minggu). Bawaan: 1 / 2 / 3 minggu untuk bobot < 12 / < 24 / >= 24 %. Dengan aturan hasil belajar
    (TS buatan pengawas): 1 minggu, 2 minggu bila bobot >= ambang, diskalakan dengan durasi proyek (pola dari proyek
    'n_acuan' minggu)."""
    if not aturan:
        d = 1 if bobot < 12 else 2 if bobot < 24 else 3
    else:
        d = 1 if bobot < aturan.get("ambang_2mgg", 12) else aturan.get("maks_mgg", 2)
        d = round(d * max(1.0, n_minggu / (aturan.get("n_acuan") or n_minggu)))
    return max(1, min(d, n_minggu))


# aturan penyusunan bawaan (sebelum belajar); bank pola 'ts_aturan' (dipelajari dari TS buatan pengawas) menimpanya
ATURAN_BAWAAN = {"k3_mgg": 2, "jeda_bangunan": 0.4, "campur_bangunan": 0.5, "jeda_dagang": 0.4, "campur_dagang": 0.5,
                 "dagang": False}
POLA_TAHAP_TAMBAHAN = (("pondasi", r"BATU KOSONG"), ("rangka atap", r"RING ?- ?RING|TATAB|GRANTANGAN"))


def aturan_susun(pakai_bank=True):
    a = dict(ATURAN_BAWAAN)
    if pakai_bank:
        try:
            import pola_jadwal as pj
            b = (pj.muat_bank() or {}).get("ts_aturan")
            if b:
                a.update(b)
                a["belajar"] = True
        except Exception:  # noqa: BLE001
            pass
    return a


def per_dagang(items, ambang=0.7):
    """True bila grup RAB = JENIS PEKERJAAN (grup Beton, Kusen, Atap, Plafon, Cat, ...: tiap grup didominasi satu
    tahap), bukan per BANGUNAN (angkul-angkul, pagar depan, ...: tiap grup campuran tahap)."""
    gr = {}
    for x in items:
        if x["tahap"] in ("persiapan", "akhir"):
            continue
        gr.setdefault(x["grup"], {}).setdefault(x["tahap"], 0.0)
        gr[x["grup"]][x["tahap"]] += x["bobot"]
    if len(gr) < 3:
        return False
    dom = [max(v.values()) / (sum(v.values()) or 1) for v in gr.values()]
    return sum(dom) / len(dom) >= ambang


def susun(baris, n_minggu, jenis=None, pakai_bank=True, aturan=None):
    """Isi 'mulai' (minggu ke-, 1-based) & 'durasi' tiap item secara otomatis. Mengubah `baris` di tempat.
    jenis: teks nama paket/kegiatan (untuk memilih pola jenis bangunan: sekolah, pasar, gedung, ...).
    Bila bank pola bawaan (template/bank_pola_jadwal.json, hasil belajar dari laporan fisik yang sudah selesai)
    tersedia, aturan susun hasil belajar (TS pengawas) dipakai. Sebaran bobot lalu dibentuk menjadi kurva S baku:
    rencana per minggu naik lalu turun simetris 1,2,3,..,puncak,..,3,2,1 (bentuk_s); pakai_bank=False -> aturan
    tahap saja, bobot dibagi rata."""
    items = [x for x in baris if x["jenis"] in ("item", "subitem") and (x.get("bobot") or 0) > 0]
    for x in items:
        x.pop("porsi", None)  # sebaran lama (bank pola / TS lama) disusun ulang
    N = max(1, n_minggu)
    at = dict(ATURAN_BAWAAN, **aturan, belajar=True) if aturan else aturan_susun(pakai_bank)
    belajar = at.get("belajar")
    if belajar:  # tahap yang sering salah kenal (batu kosong = pondasi; ring-ring / tatab = rangka atap Bali)
        for x in items:
            for t, pola in POLA_TAHAP_TAMBAHAN:
                if re.search(pola, x["uraian"].upper()):
                    x["tahap"] = t
    dagang = belajar and per_dagang(items)
    jeda_f = at["jeda_dagang"] if dagang else at["jeda_bangunan"]
    campur = at["campur_dagang"] if dagang else at["campur_bangunan"]
    awal_kerja = 2 if N >= 4 else 1
    # bangunan = grup yang punya item non-persiapan. RAB per JENIS PEKERJAAN (grup Beton, Atap, Cat, ...): seluruh
    # pekerjaan dianggap satu bangunan supaya tahapnya berurutan di sepanjang proyek (bukan grup demi grup).
    kunci_grup = (lambda x: 0) if dagang else (lambda x: x["grup"])
    bangunan = []
    for x in items:
        if x["tahap"] not in ("persiapan", "akhir") and kunci_grup(x) not in bangunan:
            bangunan.append(kunci_grup(x))
    G = max(1, len(bangunan))
    rentang = N - awal_kerja + 1
    jeda = int(rentang * jeda_f / (G - 1)) if G > 1 else 0
    for x in items:
        if x["tahap"] == "persiapan":
            x["mulai"], x["durasi"] = 1, (min(at["k3_mgg"], N) if re.search(r"SMKK|\bK3\b|KESELAMATAN",
                                                                            x["uraian"].upper()) else 1)
        elif x["tahap"] == "akhir":
            x["mulai"], x["durasi"] = N, 1
    for i, g in enumerate(bangunan):
        mulai_g = min(awal_kerja + i * jeda, N)
        L = N - mulai_g + 1
        isi = [x for x in items if kunci_grup(x) == g and x["tahap"] not in ("persiapan", "akhir")]
        # jendela tiap tahap: bersambung tanpa celah, panjang ~ campuran bobot & jumlah item
        ada = [t for t in TAHAP if any(x["tahap"] == t for x in isi)]
        T = sum(x["bobot"] for x in isi) or 1
        n = len(isi) or 1
        berat = {t: campur * sum(x["bobot"] for x in isi if x["tahap"] == t) / T +
                 (1 - campur) * sum(1 for x in isi if x["tahap"] == t) / n for t in ada}
        kum = 0.0
        for t in ada:
            a0 = int(kum * L)
            kum += berat[t]
            a1 = max(a0, math.ceil(kum * L - 1e-9) - 1)
            ws, Ls = mulai_g + a0, a1 - a0 + 1
            anggota = [x for x in isi if x["tahap"] == t]
            for j, x in enumerate(anggota):
                d = min(durasi(x["bobot"], N, at if belajar else None), Ls)
                if x["bobot"] >= 0.5 * sum(y["bobot"] for y in anggota):
                    d = Ls  # item dominan di tahapnya mengisi seluruh jendela tahap
                m = ws + (j * Ls) // len(anggota)
                x["mulai"], x["durasi"] = max(ws, min(m, ws + Ls - d)), d
    for x in items:  # jaga-jaga (mis. tanpa bangunan)
        x.setdefault("mulai", 1)
        x.setdefault("durasi", 1)
    if pakai_bank and not aturan:
        # kurva S baku: rencana per minggu naik lalu turun simetris (1,2,3,..,puncak,..,3,2,1)
        bentuk_s(baris, N, kurva_segitiga(N), at.get("ambang_2mgg", 12) if belajar else 12)
    return baris


def _isi_jendela(anggota, ws, Ls):
    """Item-item satu jendela (minggu ws, panjang Ls): item dominan (>= 50 % bobot) mengisi seluruh jendela, item
    lain 1-3 minggu (menurut bobot) disebar berurutan di jendela."""
    for j, x in enumerate(anggota):
        d = min(durasi(x["bobot"], Ls), Ls)
        if x["bobot"] >= 0.5 * sum(y["bobot"] for y in anggota):
            d = Ls
        m = ws + (j * Ls) // len(anggota)
        x["mulai"], x["durasi"] = max(ws, min(m, ws + Ls - d)), d


AMBANG_SERPIH = 0.15


def kurva_segitiga(n_minggu):
    """Kurva S rencana baku: bobot PER MINGGU naik lalu turun simetris (1, 2, 3, ..., puncak, ..., 3, 2, 1),
    sehingga kumulatifnya berbentuk S. -> kumulatif % minggu 1..n."""
    N = max(1, n_minggu)
    w = [min(i, N + 1 - i) for i in range(1, N + 1)]
    t, k, out = sum(w), 0, []
    for x in w:
        k += x
        out.append(k / t * 100)
    return out


def bentuk_s(baris, n_minggu, target=None, ambang_utuh=12.0):
    """Sebar bobot item supaya rencana PER MINGGU mengikuti `target` (kumulatif %, bawaan kurva_segitiga: naik lalu
    turun simetris). Item diurutkan menurut jadwal awal (minggu mulai, lalu urutan baris) dan dideret di sumbu
    kumulatif 0..100; posisi tiap item dipetakan ke minggu lewat target. Item kecil (bobot < ambang_utuh) utuh di
    minggu tempat titik tengahnya jatuh; item besar dibagi ke minggu-minggu yang dilaluinya (serpihan tepi
    < AMBANG_SERPIH digabung). Hasil: 'porsi' {minggu: nilai} + mulai/durasi."""
    N = max(1, n_minggu)
    target = target or kurva_segitiga(N)
    items = [x for x in baris if x["jenis"] in ("item", "subitem") and x.get("bobot") and x.get("mulai")]
    if not items or len(target) != N:
        return baris
    tot = sum(x["bobot"] for x in items)
    T = [0.0] + [max(0.0, min(100.0, t)) / 100 * tot for t in target]
    for i in range(1, len(T)):
        T[i] = max(T[i], T[i - 1])
    T[-1] = tot

    def minggu_di(p):  # minggu (1..N) tempat posisi kumulatif p jatuh
        for w in range(1, N + 1):
            if p <= T[w] + 1e-9:
                return w
        return N
    urut = sorted(range(len(items)), key=lambda i: (items[i]["mulai"], i))
    c = 0.0
    for i in urut:
        x = items[i]
        c0, c1 = c, c + x["bobot"]
        c = c1
        wt = minggu_di((c0 + c1) / 2)
        if x["bobot"] < ambang_utuh and x["bobot"] <= 0.5 * (T[wt] - T[wt - 1]):
            baru = {wt: x["bobot"]}
        else:
            baru = {}
            for w in range(1, N + 1):
                ov = min(c1, T[w]) - max(c0, T[w - 1])
                if ov > 1e-12:
                    baru[w] = baru.get(w, 0.0) + ov
            while len(baru) > 1:
                u0, u1 = min(baru), max(baru)
                tepi = u0 if baru[u0] <= baru[u1] else u1
                # serpihan tepi digabung hanya bila memang kecil (< 15 % item DAN < 1 % bobot total), supaya item
                # besar tetap mengikuti kurva (tidak menumpuk di satu minggu)
                if baru[tepi] >= min(AMBANG_SERPIH * x["bobot"], 0.01 * tot):
                    break
                tetangga = tepi + 1 if tepi == u0 else tepi - 1
                baru[tetangga] = baru.get(tetangga, 0.0) + baru.pop(tepi)
        x["_porsi"] = baru
    _rapikan_s(items, [T[w] - T[w - 1] for w in range(1, N + 1)])
    for x in items:
        baru = {w: v for w, v in x.pop("_porsi").items() if v > 1e-6}
        x["porsi"] = {str(u): round(v, 6) for u, v in sorted(baru.items())}
        x["mulai"], x["durasi"] = min(baru), max(baru) - min(baru) + 1
    return baris


def _rapikan_s(items, sasaran, putaran=300):
    """Perhalus: geser item satu-minggu ke minggu tetangga bila mengurangi selisih terhadap sasaran per minggu dan
    pelanggaran pola naik-lalu-turun (urutan pekerjaan bergeser paling banyak 2 minggu)."""
    N = len(sasaran)
    puncak = max(range(N), key=lambda i: sasaran[i])

    def skor(P):
        sel = sum(abs(a - b) for a, b in zip(P, sasaran))
        langgar = sum(max(0.0, P[i] - P[i + 1]) for i in range(min(puncak, N - 1))) + \
            sum(max(0.0, P[i + 1] - P[i]) for i in range(puncak, N - 1))
        return sel + 3 * langgar
    P = [0.0] * N
    for x in items:
        for w, v in x["_porsi"].items():
            P[w - 1] += v
    satu = [x for x in items if len(x["_porsi"]) == 1]
    asal = {id(x): next(iter(x["_porsi"])) for x in satu}
    kini = skor(P)
    for _ in range(putaran):
        maju = False
        for x in sorted(satu, key=lambda x: -sum(x["_porsi"].values())):  # item besar dulu
            if len(x["_porsi"]) != 1:  # sudah dibagi ke tetangga
                continue
            (w, v), = x["_porsi"].items()
            for u in (w - 1, w + 1):
                if not 1 <= u <= N or abs(u - asal[id(x)]) > 2:
                    continue
                P[w - 1] -= v
                P[u - 1] += v
                sk = skor(P)
                if sk < kini - 1e-9:
                    kini, x["_porsi"], maju = sk, {u: v}, True
                    break
                P[u - 1] -= v
                P[w - 1] += v
            if maju:
                break
        if not maju:  # item yang terbagi ke minggu bersebelahan: geser porsinya di antara minggu-minggu itu
            for x in items:
                ws_ = sorted(x["_porsi"])
                if len(ws_) == 1:  # item satu-minggu yang besar (> separuh sasaran minggunya) boleh dibagi ke tetangga
                    w = ws_[0]
                    if x["_porsi"][w] > 0.5 * sasaran[w - 1]:
                        for u in (w - 1, w + 1):
                            if 1 <= u <= N and P[u - 1] < sasaran[u - 1] and P[w - 1] > sasaran[w - 1]:
                                x["_porsi"].setdefault(u, 0.0)
                        ws_ = sorted(x["_porsi"])
                for w, u in zip(ws_, ws_[1:]):
                    if u != w + 1:
                        continue
                    a_, b_ = x["_porsi"][w], x["_porsi"][u]
                    d = ((P[w - 1] - sasaran[w - 1]) - (P[u - 1] - sasaran[u - 1])) / 2  # + = pindah w -> u
                    d = max(-b_ * 0.9, min(a_ * 0.9, d))  # tiap minggu item tetap berisi
                    if abs(d) < 1e-6:
                        continue
                    P[w - 1] -= d
                    P[u - 1] += d
                    sk = skor(P)
                    if sk < kini - 1e-9:
                        kini, maju = sk, True
                        x["_porsi"][w], x["_porsi"][u] = a_ - d, b_ + d
                    else:
                        P[w - 1] += d
                        P[u - 1] -= d
            if not maju:
                break


def bagi(bobot, mulai, d, n_minggu):
    """{minggu: bobot} dibagi rata, 3 desimal, sisa pembulatan ke minggu terakhir."""
    mulai = max(1, min(int(mulai), n_minggu))
    d = max(1, min(int(d), n_minggu - mulai + 1))
    per = math.floor(bobot / d * 1000) / 1000
    hasil = {mulai + i: per for i in range(d)}
    hasil[mulai + d - 1] = round(bobot - per * (d - 1), 3)
    return hasil


def sebaran(x, n_minggu):
    """{minggu: bobot} item: 'porsi' tetap (mis. dari time schedule lama, {minggu: nilai}) diskalakan ke bobot item
    (3 desimal, sisa pembulatan ke minggu terakhir); tanpa porsi -> dibagi rata (bagi)."""
    porsi = {int(w): float(v) for w, v in (x.get("porsi") or {}).items() if v and 1 <= int(w) <= n_minggu}
    if not porsi:
        return bagi(x["bobot"], x["mulai"], x.get("durasi") or 1, n_minggu)
    tot, w_akhir = sum(porsi.values()), max(porsi)
    hasil = {w: round(v / tot * x["bobot"], 3) for w, v in sorted(porsi.items()) if w != w_akhir}
    hasil[w_akhir] = round(x["bobot"] - sum(hasil.values()), 3)
    return dict(sorted(hasil.items()))


def cocokkan(baru, lama):
    """Pasangan (indeks baru, indeks lama) dua daftar item ({'uraian'}), berdasar urutan & uraian."""
    import difflib
    norm = lambda s: re.sub(r"[^a-z0-9]+", " ", " ".join(str(s or "").split()).lower()).strip()  # noqa: E731
    a, b = [norm(x["uraian"]) for x in baru], [norm(x["uraian"]) for x in lama]
    if len(a) == len(b) and sum(x == y for x, y in zip(a, b)) >= 0.8 * len(a):
        return list(zip(range(len(a)), range(len(b))))
    pas = []
    for blk in difflib.SequenceMatcher(None, a, b, autojunk=False).get_matching_blocks():
        pas += [(blk.a + i, blk.b + i) for i in range(blk.size)]
    return pas


def ikut_ts_awal(baris, path, n_minggu, w_add):
    """Re-schedule addendum: item yang ada di TS awal tetap di minggu-minggu jadwal awalnya (bobot = bobot CCO,
    sebaran per minggu sebanding TS awal); item baru dijadwalkan mulai minggu addendum (w_add). -> info."""
    try:
        ts = baca_ts(path)
    except SystemExit:
        return None
    lama = [b for b in ts["baris"] if b["jenis"] in ("item", "subitem") and b.get("bobot")]
    lama_semua = [b for b in ts["baris"] if b["jenis"] in ("item", "subitem")]
    semua = [x for x in baris if x["jenis"] in ("item", "subitem")]
    for ib, il in cocokkan(semua, lama_semua):  # kolom KONTRAK: termasuk item yang dihapus di addendum (bobot 0)
        semua[ib]["kontrak"] = {"sheet": ts["sheet"], "r": lama_semua[il]["r"], "vol": lama_semua[il].get("vol"),
                                "bobot": lama_semua[il].get("bobot"), "kol": ts.get("kol") or {}}
    item = [x for x in semua if x.get("bobot")]
    pas = cocokkan(item, lama)
    ikut = set()
    for ib, il in pas:
        porsi = {w + 1: v for w, v in enumerate(lama[il].get("mg") or []) if v and w < n_minggu}
        x = item[ib]
        if porsi:
            x["porsi"] = {str(w): v for w, v in porsi.items()}
            x["mulai"], x["durasi"] = min(porsi), max(porsi) - min(porsi) + 1
            ikut.add(ib)
    baru = []
    for i, x in enumerate(item):
        if i not in ikut:
            x.pop("porsi", None)
            x["mulai"] = max(int(x.get("mulai") or 1), w_add)
            x["durasi"] = max(1, min(int(x.get("durasi") or 1), n_minggu - x["mulai"] + 1))
            baru.append(x["uraian"])
    return {"ts": ts["sheet"], "ikut": len(ikut), "baru": baru}


def rencana(baris, n_minggu):
    """(per_minggu, kumulatif) dalam % dari jadwal baris."""
    per = [0.0] * n_minggu
    for x in baris:
        if x["jenis"] in ("item", "subitem") and x.get("bobot") and x.get("mulai"):
            for w, v in sebaran(x, n_minggu).items():
                per[w - 1] += v
    kum, s = [], 0.0
    for v in per:
        s += v
        kum.append(round(s, 3))
    return [round(v, 3) for v in per], kum


# ----------------------------------------------------------------- data kontrak dari sheet Database
def data_database(path):
    """Data kontrak dari sheet 'Database' (format template laporan fisik) di file yang sama, bila ada."""
    import openpyxl
    try:
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    except Exception:  # noqa: BLE001
        return {}
    nama = next((n for n in wb.sheetnames if n.strip().upper() == "DATABASE"), None)
    if not nama:
        return {}
    import laporan_lengkap as ll
    label = {lb: key for lb, key in ll.DB_LABEL}
    data, sebelum = {}, None
    for row in wb[nama].iter_rows(min_row=1, max_row=44, max_col=3, values_only=True):
        lb = " ".join(str(row[1] or "").split()).upper()
        v = row[2]
        key = label.get(lb)
        if lb == "DIREKTUR":
            key = "dirkontraktor" if sebelum == "kontraktor" else "dirkonsultan"
        if key in ("kontraktor", "konsultan"):
            sebelum = key
        if key and key not in data and v not in (None, ""):
            data[key] = v
    tambahan = {lb: key for lb, key in ll.DB_TAMBAHAN}
    for row in wb[nama].iter_rows(min_row=1, max_row=12, min_col=5, max_col=6, values_only=True):
        key = tambahan.get(" ".join(str(row[0] or "").split()).upper())
        if key and key not in data and row[1] not in (None, ""):
            data[key] = row[1]
    return data


# ----------------------------------------------------------------- baca sheet TS (time schedule)
def cari_sheet_ts(nama_sheet, add=False):
    """Sheet time schedule; add=True: re-schedule addendum ('TS Add' / 'SC add')."""
    for n in nama_sheet:
        u = " ".join(n.strip().upper().split())
        if add and u in ("TS ADD", "SC ADD", "RE-SCHEDULE", "RE SCHEDULE", "TS ADDENDUM"):
            return n
        if not add and u in ("TS", "TIME SCHEDULE", "KURVA S", "KURVA-S", "SCHEDULE", "JADWAL", "SC"):
            return n
    return None


def baca_ts(path, sheet=None, add=False):
    """Baca sheet TS (buatan app / template laporan fisik): minggu, baris item (jenis, no, uraian, vol, sat,
    jumlah, bobot, mg = bobot rencana per minggu) dan rencana kumulatif per minggu."""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    sheet = sheet or cari_sheet_ts(wb.sheetnames, add)
    if not sheet:
        raise SystemExit("Sheet TS Add (re-schedule addendum) tidak ada di file itu. Buat Kurva S dari sheet CCO dulu."
                         if add else "Sheet TS (time schedule) tidak ada di file itu. Buat Kurva S dulu.")
    ws = wb[sheet]
    def t(v):  # sel rumus rujukan ke sel kosong berisi 0: anggap kosong
        return "" if v is None or v == 0 or v == "0" else " ".join(str(v).split())
    r_judul = next((r for r in range(1, 120) if t(ws.cell(r, 2).value).upper() == "NO" and
                    "URAIAN" in t(ws.cell(r, 3).value).upper()), None)
    if not r_judul:
        raise SystemExit(f"Sheet '{sheet}': kepala tabel (NO / URAIAN PEKERJAAN) tidak ditemukan.")
    r_mg = r_judul + 1
    from openpyxl.utils import get_column_letter

    def tersembunyi(c):
        for d in ws.column_dimensions.values():  # lebar kolom tersimpan per rentang (min..max)
            if d.min and d.max and d.min <= c <= d.max:
                return bool(d.hidden)
        return bool(ws.column_dimensions[get_column_letter(c)].hidden)
    # kolom dikenali dari kepala tabel: VOLUME / BOBOT (RE - SCHEDULE: sub-kolom KONTRAK | ADD. -> pakai ADD.),
    # nomor minggu 1, 2, 3, ... di baris di bawah judul (TS app: minggu mulai L; RE - SCHEDULE: N)
    def kolom_judul(awal, cadangan):
        c = next((c for c in range(3, 20) if t(ws.cell(r_judul, c).value).upper().startswith(awal)), None)
        if c is None:
            return cadangan, False
        add = t(ws.cell(r_judul + 2, c).value).upper().startswith("KONTRAK")
        return (c + 1 if add else c), add
    k_vol, add_vol = kolom_judul("VOLUME", 7)
    k_bobot, _ = kolom_judul("BOBOT", 10)
    k_sat = k_vol + 1
    k_nilai = next((c for c in range(3, 20) if t(ws.cell(r_judul, c).value).upper().startswith("NILAI")), 9)
    c1 = next((c for c in range(k_bobot + 1, min(ws.max_column, k_bobot + 6) + 1)
               if ws.cell(r_mg, c).value == 1), 12)
    k_mg = []
    for c in range(c1, ws.max_column + 1):
        v = ws.cell(r_mg, c).value
        if not (isinstance(v, (int, float)) and v == c - c1 + 1):
            break
        if not tersembunyi(c):
            k_mg.append(c)
    minggu = []
    for c in k_mg:
        a, b = ke_tanggal(ws.cell(r_mg + 1, c).value), ke_tanggal(ws.cell(r_mg + 2, c).value)
        minggu.append((c - c1 + 1, a, b))
    r_jumlah = next(r for r in range(r_mg + 3, ws.max_row + 1) if t(ws.cell(r, 5).value).upper() == "JUMLAH")
    baris = []
    for r in range(r_mg + 3, r_jumlah):
        no, ur, d_ = t(ws.cell(r, 2).value), t(ws.cell(r, 3).value), t(ws.cell(r, 4).value)
        vol = ws.cell(r, k_vol).value
        if not (no or ur or d_):
            continue
        vol = vol if isinstance(vol, (int, float)) else None
        bobot = ws.cell(r, k_bobot).value if isinstance(ws.cell(r, k_bobot).value, (int, float)) else 0
        # baris bervolume / berbobot = pekerjaan (item), apa pun pola nomornya (mis. 'A.1', 'D.II.B.1' bukan
        # kepala sub-pekerjaan bila punya volume); pola nomor hanya untuk baris judul tanpa volume
        if ur == "-" and d_:
            jenis, ur = "subitem", d_
        elif vol or bobot:
            jenis = "item"
        elif jenis_nomor(no) == "grup":
            jenis = "grup"
        elif jenis_nomor(no) == "subgrup":
            jenis = "subgrup"
        else:
            jenis = "induk"
        b = {"jenis": jenis, "no": no if jenis != "subitem" else "-", "uraian": ur, "r": r}
        if jenis in ("item", "subitem"):
            b.update(vol=vol or 0, sat=t(ws.cell(r, k_sat).value), jumlah=ws.cell(r, k_nilai).value,
                     bobot=bobot or 0,
                     mg=[(ws.cell(r, c).value if isinstance(ws.cell(r, c).value, (int, float)) else 0) for c in k_mg])
        baris.append(b)
    r_kum = next((r for r in range(r_jumlah, r_jumlah + 6) if t(ws.cell(r, 5).value).upper() == "KOMULATIF"), None)
    kum = [ws.cell(r_kum, c).value or 0 for c in k_mg] if r_kum else rencana(
        [dict(b, mulai=None) for b in baris], len(minggu))[1]
    L = get_column_letter
    return {"sheet": sheet, "path": path, "minggu": minggu, "baris": baris, "kumulatif": kum, "r_kum": r_kum,
            "kol_mg": k_mg,
            "kol": {"vol": L(k_vol), "sat": L(k_sat), "nilai": L(k_nilai), "bobot": L(k_bobot)}, "add": add_vol}


# ----------------------------------------------------------------- baca sheet Mingguan
def baca_mingguan(path, sheet=None):
    """Baca sheet Mingguan (template laporan fisik): minggu [(no, mulai, akhir, kolom awal blok)], baris item
    (jenis, no, uraian, vol, sat, bobot, dalam = volume 'dalam minggu ini' per minggu, sd = s/d minggu ini) dan
    rencana kumulatif per minggu."""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    sheet = sheet or next((n for n in wb.sheetnames if n.strip().upper().startswith("MINGGUAN")), None)
    if not sheet:
        raise SystemExit("Sheet Mingguan tidak ada di file itu. Buat Laporan Mingguan dulu.")
    ws = wb[sheet]

    def t(v):
        return "" if v is None or v == 0 or v == "0" else " ".join(str(v).split())
    r_judul = next((r for r in range(1, 40) if t(ws.cell(r, 2).value).upper() == "NO" and
                    "URAIAN" in t(ws.cell(r, 3).value).upper()), None)
    if not r_judul:
        raise SystemExit(f"Sheet '{sheet}': kepala tabel (No / Uraian Pekerjaan) tidak ditemukan.")
    r_mg = next(r for r in range(1, r_judul) if any(t(ws.cell(r, c).value).upper().startswith("MINGGU ")
                                                  for c in range(11, 20)))
    minggu = []
    for c in range(11, ws.max_column + 1):
        m = re.match(r"MINGGU\s+([IVXL]+|\d+)$", t(ws.cell(r_mg, c).value).upper())
        if m:
            n = ROMAWI.index(m.group(1)) if m.group(1) in ROMAWI else int(m.group(1))
            minggu.append((n, ke_tanggal(ws.cell(r_mg + 1, c).value), ke_tanggal(ws.cell(r_mg + 3, c).value), c - 2))
    r_jumlah = next(r for r in range(r_judul + 4, ws.max_row + 1) if t(ws.cell(r, 8).value).upper() == "JUMLAH")
    baris = []
    for r in range(r_judul + 4, r_jumlah):
        no, ur, d_ = t(ws.cell(r, 2).value), t(ws.cell(r, 3).value), t(ws.cell(r, 4).value)
        if not (no or ur or d_):
            continue
        vol = ws.cell(r, 8).value if isinstance(ws.cell(r, 8).value, (int, float)) else None
        bobot = ws.cell(r, 10).value if isinstance(ws.cell(r, 10).value, (int, float)) else 0
        # baris bervolume / berbobot = pekerjaan (item), apa pun pola nomornya (mis. 'A.1', 'D.II.B.1' bukan
        # kepala sub-pekerjaan bila punya volume); pola nomor hanya untuk baris judul tanpa volume
        if ur == "-" and d_:
            jenis, ur = "subitem", d_
        elif vol or bobot:
            jenis = "item"
        elif jenis_nomor(no) == "grup":
            jenis = "grup"
        elif jenis_nomor(no) == "subgrup":
            jenis = "subgrup"
        else:
            jenis = "induk"
        b = {"jenis": jenis, "no": no if jenis != "subitem" else "-", "uraian": ur, "r": r}
        if jenis in ("item", "subitem"):
            num = lambda v: v if isinstance(v, (int, float)) else 0  # noqa: E731
            b.update(vol=vol or 0, sat=t(ws.cell(r, 9).value), bobot=bobot,
                     dalam=[num(ws.cell(r, c + 1).value) for _, _, _, c in minggu],
                     sd=[num(ws.cell(r, c + 2).value) for _, _, _, c in minggu])
        baris.append(b)
    r_ren = next((r for r in range(r_jumlah, r_jumlah + 6) if t(ws.cell(r, minggu[0][3] + 2).value).upper() ==
                  "RENCANA"), None) if minggu else None
    rencana = [ws.cell(r_ren, c + 4).value or 0 for _, _, _, c in minggu] if r_ren else []
    return {"sheet": sheet, "path": path, "minggu": minggu, "baris": baris, "rencana": rencana, "r_ren": r_ren}


def main():
    import argparse
    import baca_rab as br
    ap = argparse.ArgumentParser(description="Jadwal otomatis (time schedule) dari MC-0")
    ap.add_argument("mc0")
    ap.add_argument("--sheet", default="")
    ap.add_argument("--mulai", default="")
    ap.add_argument("--waktu", type=int, default=0)
    a = ap.parse_args()
    db = data_database(a.mc0)
    mulai = ke_tanggal(a.mulai) or ke_tanggal(db.get("tglspk")) or ke_tanggal(db.get("tglspmk"))
    waktu = a.waktu or int(float(db.get("waktu") or 0))
    mg = minggu_kalender(mulai, waktu)
    if not mg:
        raise SystemExit("Tanggal SPK & waktu pelaksanaan belum diketahui: isi --mulai & --waktu.")
    rab = br.baca(a.mc0, sheet=a.sheet or None, ikut_sembunyi=True)
    baris = susun(baris_dari_rab(rab), len(mg))
    print(f"{len(mg)} minggu: " + ", ".join(f"{n}:{x:%d/%m}-{y:%d/%m}" for n, x, y in mg))
    for x in baris:
        if x["jenis"] in ("item", "subitem"):
            print(f"  {x['no']:>3} {x['uraian'][:44]:44} {x['bobot']:7.3f}  {x['tahap']:12} "
                  f"mg {x['mulai']}-{x['mulai'] + x['durasi'] - 1}")
    per, kum = rencana(baris, len(mg))
    print("rencana  ", per)
    print("kumulatif", kum)


if __name__ == "__main__":
    main()
