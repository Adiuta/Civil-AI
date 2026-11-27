#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Pembelajaran pola Time Schedule dari laporan fisik yang sudah jadi.

Prinsipnya: dari tiap laporan hanya diambil *pola jadwal yang sudah dianonimkan* — kapan tiap jenis
pekerjaan dikerjakan (minggu ke berapa, relatif terhadap total durasi), bobotnya, serta rencana vs
realisasinya. Nama paket, kontraktor, tanggal persis, nilai persis, desa/alamat TIDAK diambil.

Alur:
  - ringkas_proyek(d)            : satu laporan (hasil buat_laporan.baca_laporan_fisik) -> ringkasan anonim
  - gabung(daftar_ringkasan)     : banyak ringkasan -> bank pola (statistik per kategori)
  - sebaran_rencana(bank, meta)  : saran bobot per minggu per kategori untuk proyek baru

Isi ringkasan sengaja dibuat bisa dibaca mata (dict/JSON) supaya pengguna dapat memeriksa persis apa
yang akan dikirim sebelum menyetujui (opt-in).
"""
import datetime as dt
import hashlib
import re

VERSI = 1

# Kata kunci -> kategori baku. Dicek berurutan (yang pertama cocok menang), jadi yang lebih spesifik di atas.
# Daftar ini sengaja mudah ditambah; nama asli item TIDAK pernah ikut disimpan, hanya kategorinya.
KATEGORI = [
    ("Persiapan / K3", r"papan nama|bouwplank|bowplank|direksi ?keet|k3|keselamatan|safety|helm|sepatu|"
                       r"rompi|sarung tangan|spanduk|banner|poster|rambu|p3k|pagar sementara|mobilisasi|"
                       r"pembersihan|dokumentasi|pengukuran|uitzet|sewa|administrasi|papan (proyek|informasi)|"
                       r"smkk|bpjs|masker|covid|alat pelindung|\bapd\b"),
    ("Bongkaran", r"bongkar|pembongkaran|membongkar"),
    ("Ornamen Bali / batu candi / paras", r"batu candi|paras|karang (manuk|simbar|asti|boma|gajah|tapel)|murda|"
                                         r"celedu|ukiran|ornamen|patra|pepalihan|candi bentar|arca|tempelan batu"),
    ("Galian / urugan tanah", r"galian|gali |urugan|urug |timbun|pemadatan|tanah|pasir urug|sirtu|buangan"),
    ("Pondasi", r"pondasi|footplat|foot ?plat|tapak|strauss|bor ?pile|pancang|cerucuk|batu kosong|aanstamping|anstamping"),
    ("Beton bertulang", r"beton|sloof|kolom|balok|ring ?balk|plat lantai|pelat|\bcor\b|pembesian|besi|wire ?mesh|"
                        r"bekisting|begisting|begesting|fc ?= ?|k-?\d{3}|readymix|ready ?mix|1 ?: ?2 ?: ?3"),
    ("Pasangan dinding", r"pas(angan)?\.? ?(bata|batu|dinding|rollag|roster|bata ?ringan|hebel|batako)|dinding|"
                         r"bata|batako|rollag"),
    ("Plesteran / acian", r"plester|\baci\b|acian|benangan|sponengan|skoning"),
    ("Lantai / keramik", r"keramik|granit|tegel|lantai|rabat|screed|flooring|hardener|homogenous|homogeneous|plint"),
    ("Kusen / pintu / jendela", r"kusen|pintu|jendela|daun pintu|daun jendela|boven|kaca|railing|roster|folding"),
    ("Kunci / penggantung", r"kunci|engsel|grendel|hak angin|kait angin|door ?closer|handle|penggantung"),
    ("Rangka atap / kuda-kuda", r"kuda-?kuda|rangka atap|gording|kaso|usuk|\breng\b|baja ringan|truss"),
    ("Penutup atap", r"atap|genteng|spandek|spandeck|\bseng\b|asbes|bubungan|\bnok\b|talang|lisplank|listplank|"
                     r"lisplang"),
    ("Plafon", r"plafon|plafond|gypsum|gipsum|grc|kalsiboard|calsiboard|hollow"),
    ("Pengecatan", r"\bcat\b|pengecatan|mengecat|plamir|plamur|meni|waterproof|coating|polituran|pelitur"),
    ("Sanitasi / plumbing", r"sanitair|sanitasi|closet|kloset|wastafel|urinoir|kran|keran|pipa|septic|septik|"
                            r"resapan|\bwc\b|floor ?drain|\bbak\b|air bersih|air kotor"),
    ("Listrik / elektrikal", r"listrik|lampu|saklar|sakelar|stop ?kontak|instalasi (titik|listrik)|kabel|mcb|"
                             r"panel|grounding|penangkal petir|\barde\b|titik |potocell|photocell|\bled\b"),
    ("Drainase / saluran luar", r"saluran|drainase|gorong|u-?ditch|uditch|buis|\bgot\b|selokan|bak kontrol"),
    ("Pekerjaan jalan / paving", r"paving|rabat beton jalan|\blpa\b|\blpb\b|agregat|aspal|hotmix|lataston|"
                                 r"prime coat|tack coat|base course|perkerasan|kanstin|kansteen|kanstein|kerb"),
    ("Taman / lansekap", r"taman|rumput|tanaman|lansekap|landscape|planter|pohon|area bermain|wahana|"
                         r"air mancur|play ?ground|skate"),
    ("Servis / perbaikan", r"servis|service|perbaikan|reparasi|retak|existing"),
    ("Finishing / lain-lain", r"finishing|pembersihan akhir|akhir"),
]
_KATEGORI_RE = [(nama, re.compile(pola, re.I)) for nama, pola in KATEGORI]

# Jenis bangunan dari nama paket (hanya untuk mengelompokkan proyek sejenis; nama paket tidak disimpan).
JENIS_BANGUNAN = [
    ("Jalan", r"\bjalan\b|ruas|hotmix|aspal|peningkatan jalan|rigid"),
    ("Jembatan / box culvert", r"jembatan|box culvert|gorong-gorong besar"),
    ("Drainase / irigasi", r"drainase|irigasi|saluran|normalisasi|senderan|talud|bronjong|embung|bendung"),
    ("Sekolah", r"sekolah|\bsdn?\b|\bsmpn?\b|\bsman?\b|\bsmkn?\b|\bpaud\b|\btk\b|ruang kelas|\brkb\b|"
                r"perpustakaan|laboratorium"),
    ("Kesehatan", r"puskesmas|pustu|posyandu|rumah sakit|\brsud\b|poskesdes|klinik"),
    ("Taman / ruang publik", r"taman|alun|ruang terbuka|\brth\b|playground|skate ?park"),
    ("Pagar / gapura", r"\bpagar\b|gapura|candi bentar|penyengker|tembok penyengker"),
    ("Gedung kantor", r"kantor|gedung|balai|aula|pendopo|rupatama"),
    ("Ibadah", r"masjid|musholla|mushola|gereja|\bpura\b|vihara|klenteng"),
    ("Pasar / ekonomi", r"pasar|kios|\blos\b|ruko"),
    ("Rumah / hunian", r"rumah|hunian|rutilahu|rtlh|bedah rumah"),
    ("Olahraga / umum", r"lapangan|\bgor\b|stadion|tribun|gedung olahraga"),
    ("Air minum / sanitasi", r"air minum|\bspam\b|\bmck\b|ipal|sumur bor|reservoir|sanitasi"),
]
_JENIS_RE = [(nama, re.compile(pola, re.I)) for nama, pola in JENIS_BANGUNAN]

# Rentang nilai (rupiah) -> label. Disimpan sebagai label, bukan angka persis.
RENTANG_NILAI = [
    (50_000_000, "≤ 50 jt"), (100_000_000, "50–100 jt"), (200_000_000, "100–200 jt"),
    (500_000_000, "200–500 jt"), (1_000_000_000, "500 jt–1 M"), (2_500_000_000, "1–2,5 M"),
    (5_000_000_000, "2,5–5 M"), (float("inf"), "> 5 M"),
]


def _bersih(s):
    return re.sub(r"\s+", " ", str(s or "")).strip()


def kategori(nama):
    """Nama item bebas -> kategori baku (teks asli dibuang). 'Lain-lain' bila tak ada yang cocok."""
    t = _bersih(nama)
    for nm, rx in _KATEGORI_RE:
        if rx.search(t):
            return nm
    return "Lain-lain"


def jenis_bangunan(pekerjaan):
    t = _bersih(pekerjaan)
    for nm, rx in _JENIS_RE:
        if rx.search(t):
            return nm
    return "Lainnya"


def rentang_nilai(nilai):
    for batas, label in RENTANG_NILAI:
        if (nilai or 0) <= batas:
            return label
    return "> 5 M"


def _id_anonim(d):
    """Penanda proyek yang stabil tapi tidak bisa dibalik ke identitas: hash dari (nama paket + spk + nilai).
    Dipakai hanya agar laporan yang sama tidak terhitung dua kali, bukan untuk melacak proyek/pengguna."""
    spk = d.get("tglspk")
    tgl = spk.strftime("%Y-%m-%d") if isinstance(spk, dt.date) else ""
    bahan = f"{_bersih(d.get('pekerjaan')).lower()}|{tgl}|{int(d.get('nilai') or 0)}"
    return hashlib.sha256(bahan.encode("utf-8")).hexdigest()[:16]


def ringkas_proyek(d):
    """Hasil baca_laporan_fisik -> ringkasan jadwal anonim (dict siap-JSON). None bila data tak cukup.

    Yang DIAMBIL: jenis bangunan, rentang nilai, durasi (minggu), bulan mulai, lalu per kategori pekerjaan:
    bobot (%), minggu mulai & selesai (relatif 0..1 terhadap total minggu), rencana vs realisasi kumulatif.
    Yang DIBUANG: nama paket, kontraktor, konsultan, tanggal persis, nilai persis, lokasi, nama item asli.
    """
    real = d.get("real") or []
    nw = len(real)
    if nw < 2 or not d.get("waktu"):
        return None
    spk = d.get("tglspk")

    # minggu kerja tiap item (dari daftar "dikerjakan") -> kategori -> (minggu pertama, terakhir)
    rentang_kat = {}
    for i, w in enumerate(real):
        for nm in w.get("dikerjakan", []):
            k = kategori(nm)
            a, b = rentang_kat.get(k, (i, i))
            rentang_kat[k] = (min(a, i), max(b, i))

    # bobot per kategori (dari daftar item ber-bobot)
    bobot_kat = {}
    for x in d.get("item", []):
        if x.get("jenis") == "item" and x.get("bobot"):
            bobot_kat[kategori(x["nama"])] = bobot_kat.get(kategori(x["nama"]), 0.0) + float(x["bobot"])

    kategori_set = sorted(set(rentang_kat) | set(bobot_kat))
    pola = []
    for k in kategori_set:
        a, b = rentang_kat.get(k, (None, None))
        pola.append({
            "kategori": k,
            "bobot": round(bobot_kat.get(k, 0.0), 3),
            "mulai_rel": round(a / nw, 3) if a is not None else None,     # 0 = awal proyek, 1 = akhir
            "selesai_rel": round((b + 1) / nw, 3) if b is not None else None,
            "durasi_rel": round((b - a + 1) / nw, 3) if a is not None else None,
        })

    # kurva kumulatif rencana vs realisasi (per minggu, dinormalkan ke 0..1 waktu)
    rk = d.get("rencana_kum") or []
    real_kum = [round(w.get("total", 0.0), 3) for w in real]
    return {
        "versi": VERSI,
        "id": _id_anonim(d),
        "jenis": jenis_bangunan(d.get("pekerjaan")),
        "nilai_rentang": rentang_nilai(d.get("nilai")),
        "durasi_minggu": nw,
        "durasi_hari": int(d.get("waktu") or 0),
        "bulan_mulai": spk.month if isinstance(spk, dt.date) else None,
        "ber_addendum": bool(d.get("ts_kontrak")),
        "deviasi_akhir": round(float(d.get("deviasi_akhir", 0.0)), 3) if d.get("deviasi_akhir") is not None else None,
        "progres_akhir": round(float(d.get("progres_akhir", 0.0)), 3) if d.get("progres_akhir") is not None else None,
        "rencana_kum": [round(x, 3) if x is not None else None for x in rk],
        "realisasi_kum": real_kum,
        "pola": pola,
    }


def _angka_rupiah(v):
    """'Rp. 198.217.000,00' / 198217000 -> 198217000.0 (None bila tak terbaca)."""
    if isinstance(v, (int, float)):
        return float(v)
    t = re.sub(r"[^0-9,\.]", "", str(v or ""))
    if not t:
        return None
    t = t.rstrip(",.")
    if "," in t:  # format Indonesia: titik ribuan, koma desimal
        t = t.replace(".", "").replace(",", ".")
    else:
        t = t.replace(".", "")
    try:
        return float(t)
    except ValueError:
        return None


def _kepala(ws, sampai=20):
    """Label kepala laporan mingguan (kolom B) -> nilai (kolom F / kolom pertama setelah ':')."""
    hasil, terakhir = {}, None
    for r in range(1, sampai + 1):
        lab = _bersih(ws.cell(r, 2).value).upper()
        if not lab:
            lanjut = _bersih(ws.cell(r, 6).value)
            if terakhir and lanjut and isinstance(hasil.get(terakhir), str) and not lanjut.upper().startswith("MINGGU"):
                hasil[terakhir] += " " + lanjut  # judul paket yang ditulis beberapa baris
            continue
        terakhir = None
        nilai = None
        for c in range(3, 12):
            v = ws.cell(r, c).value
            if v not in (None, "", ":"):
                nilai = v
                break
        if nilai is not None and lab not in hasil:
            hasil[lab] = nilai
            terakhir = lab
    return hasil


def _cari(kepala, *kunci):
    for k, v in kepala.items():
        if any(x in k for x in kunci):
            return v
    return None


def _kol_bobot(ws, sampai=30):
    """(baris judul, kolom BOBOT). Bila di bawah judul BOBOT ada sub-kolom KONTRAK | ADD./MC-0, dipakai yang
    paling kanan (bobot setelah addendum)."""
    for r in range(1, sampai + 1):
        for c in range(2, 20):
            if _bersih(ws.cell(r, c).value).upper().startswith("BOBOT"):
                kol = c
                for rr in (r + 1, r + 2):
                    for cc in (c + 1, c + 2):
                        t = _bersih(ws.cell(rr, cc).value).upper()
                        if t.startswith(("ADD", "MC")):
                            kol = max(kol, cc)
                return r, kol
    return None, 10


def _baca_mingguan(ws):
    """Sheet laporan mingguan (format lama & baru) -> (minggu, item).
    minggu = {no: {"dikerjakan": [nama item], "total": realisasi kumulatif %, "rencana": rencana kumulatif %|None}}
    item   = [{"jenis": "item", "nama", "bobot"}]
    Blok tiap minggu: label 'MINGGU X' di kolom c; 'dalam minggu ini' di c-1; nilai JUMLAH / RENCANA kumulatif
    di c+2 (label JUMLAH di kolom H atau di dalam blok)."""
    import buat_laporan as bl
    blok, hdr = [], None
    for r in range(1, 25):
        for c in range(1, min(ws.max_column, 400) + 1):
            v = _bersih(ws.cell(r, c).value).upper()
            if v.startswith("MINGGU ") and bl.is_romawi(v.split(" ", 1)[1].strip()):
                blok.append((bl.ROMAWI.index(v.split(" ", 1)[1].strip()), c)); hdr = r
        if blok:
            break
    if not blok:
        return {}, []
    r_bobot, kb = _kol_bobot(ws)
    kol_akhir = max(c for _, c in blok) + 3
    hasil = {no: {"dikerjakan": [], "total": None, "rencana": None} for no, _ in blok}
    item, parent, baris_jumlah = [], None, None
    for r in range(max(hdr, r_bobot or 0) + 1, ws.max_row + 1):
        label = [_bersih(ws.cell(r, c).value).upper() for c in range(2, kol_akhir)]
        if "JUMLAH" in label:
            baris_jumlah = r
            break
        b, c3, d_ = _bersih(ws.cell(r, 2).value), ws.cell(r, 3).value, ws.cell(r, 4).value
        bobot = ws.cell(r, kb).value
        if not isinstance(bobot, (int, float)) or not bobot or not (_bersih(c3) or _bersih(d_)):
            if bl.is_romawi(b):
                parent = None
            elif _bersih(c3) and _bersih(c3) not in ("0", "-"):
                parent = _bersih(c3)
            continue
        nm = bl.nama_item(c3, d_, parent)
        item.append({"jenis": "item", "nama": nm, "bobot": float(bobot)})
        for no, c in blok:
            ini = ws.cell(r, c - 1).value
            if isinstance(ini, (int, float)) and ini > 0:
                hasil[no]["dikerjakan"].append(nm)
    if baris_jumlah is None:
        return {}, item
    for r in range(baris_jumlah, min(baris_jumlah + 8, ws.max_row) + 1):
        lab = " ".join(_bersih(ws.cell(r, c).value).upper() for c in range(2, kol_akhir))
        kunci = "total" if "JUMLAH" in lab else ("rencana" if "RENCANA" in lab else None)
        if not kunci:
            continue
        for no, c in blok:
            v = ws.cell(r, c + 2).value
            if isinstance(v, (int, float)) and hasil[no][kunci] is None:
                hasil[no][kunci] = float(v)
    return {no: h for no, h in hasil.items() if h["total"] is not None}, item


def baca_untuk_belajar(path):
    """Pembaca TOLERAN untuk laporan fisik format lama/baru (dengan atau tanpa sheet Database). Cukup sheet
    'Mingguan*' (realisasi per item per minggu) + sheet TS bila ada (rencana). Hasil berbentuk sama dengan
    buat_laporan.baca_laporan_fisik sejauh yang diperlukan ringkas_proyek()."""
    import openpyxl
    import buat_laporan as bl
    wb = openpyxl.load_workbook(path, data_only=True)
    nama = {s.strip().upper(): s for s in wb.sheetnames}
    mg = sorted(k for k in nama if k.startswith("MINGGUAN"))
    if not mg:
        raise RuntimeError("tidak ada sheet Laporan Mingguan")
    utama = wb[nama[mg[0]]]
    kp = _kepala(utama)

    # realisasi gabungan semua sheet Mingguan* (Mingguan, Mingguan add, Mingguan (2), ...); item ber-bobot dari
    # sheet terakhir yang punya item (paling mutakhir, mis. setelah addendum)
    per_minggu, item = {}, []
    for k in mg:
        try:
            mm, it = _baca_mingguan(wb[nama[k]])
        except Exception:  # noqa: BLE001
            continue
        for no, h in mm.items():
            if h["dikerjakan"] or no not in per_minggu:  # sheet lanjutan (add) menimpa minggu yang sama
                per_minggu[no] = h
        if it:
            item = it
    real, i = [], 1
    while i in per_minggu:
        real.append(per_minggu[i]); i += 1
    if not real:
        raise RuntimeError("realisasi mingguan tidak terbaca")
    # rencana kumulatif tidak boleh turun (sel kosong/0 di minggu terakhir) -> dianggap tidak ada (None)
    for j in range(1, len(real)):
        a, b = real[j - 1].get("rencana"), real[j].get("rencana")
        if a is not None and b is not None and b < a:
            real[j]["rencana"] = None

    # rencana: baris RENCANA di laporan mingguan (yang benar-benar dilaporkan); bila tak ada -> sheet TS
    ts = []
    for k in ([] if any(w.get("rencana") is not None for w in real) else [ "TS", "RE-TS", "T SC", "TS PEL", "SC"]):
        if k in nama:
            try:
                ts = bl.baca_ts(wb[nama[k]])
                if ts:
                    break
            except Exception:  # noqa: BLE001
                ts = []
    rk, s_ = [], 0.0
    for j in range(len(ts[0]["minggu"]) if ts else 0):
        s_ += sum(g["minggu"][j] for g in ts); rk.append(round(s_, 3))

    if not rk and any(w.get("rencana") is not None for w in real):
        rk = [round(w["rencana"], 3) if w.get("rencana") is not None else None for w in real]

    waktu = _cari(kp, "WAKTU")
    m = re.search(r"\d+", str(waktu or ""))
    spk = bl.parse_tgl(_cari(kp, "TANGGAL SPMK", "TGL SPMK", "TANGGAL SPK", "TGL SPK", "TANGGAL KONTRAK"))
    if not spk:  # tanggal awal Minggu I di kepala kolom
        for r in range(1, 25):
            for c in range(11, 16):
                v = utama.cell(r, c).value
                if isinstance(v, dt.datetime):
                    spk = v; break
            if spk:
                break
    idx = next((j for j, w in enumerate(real) if w["total"] >= 99.999), len(real) - 1)
    return {
        "pekerjaan": _bersih(_cari(kp, "PEKERJAAN", "KEGIATAN", "PAKET")),
        "nilai": _angka_rupiah(_cari(kp, "NILAI")) or 0.0,
        "waktu": int(m.group()) if m else len(real) * 7,
        "tglspk": spk,
        "real": real,
        "item": item,
        "ts": ts,
        "ts_kontrak": None,
        "rencana_kum": rk,
        "progres_akhir": real[idx]["total"],
        "deviasi_akhir": (real[idx]["total"] - rk[idx]) if idx < len(rk) and rk[idx] is not None else None,
    }


def _flag(r):
    """Ringkasan yang wajar untuk ikut belajar? (buang data yang jelas ngawur / salah input)."""
    if not r or not r.get("pola"):
        return "kosong"
    pa = r.get("progres_akhir") or 0
    if pa < 80:
        return "progres < 80% (mungkin belum selesai)"
    if r["durasi_minggu"] < 2:
        return "durasi < 2 minggu"
    rk = r.get("realisasi_kum") or []
    if rk and rk[0] >= 90:
        return "realisasi 90% sejak minggu 1 (tidak wajar)"
    if any((p.get("bobot") or 0) > 100 for p in r["pola"]):
        return "bobot kategori > 100%"
    return None


def gabung(ringkasan_list):
    """Banyak ringkasan -> bank pola: statistik per (jenis, kategori). Data ber-flag dibuang.
    Hasil: {"n": jml proyek, "per_jenis": {...}, "kategori": {kategori: {mulai_rel rata2, dsb}}}."""
    bersih, dibuang = [], []
    terlihat = set()
    urut = sorted((r for r in ringkasan_list if r), key=lambda r: (-(r.get("progres_akhir") or 0),
                                                                  -(r.get("durasi_minggu") or 0)))
    for r in urut:
        f = _flag(r)
        if f:
            dibuang.append((r.get("id"), f)); continue
        if r["id"] in terlihat:
            continue
        terlihat.add(r["id"]); bersih.append(r)

    def stat(xs):
        xs = [x for x in xs if x is not None]
        if not xs:
            return None
        xs.sort()
        n = len(xs)
        return {"n": n, "min": round(xs[0], 3), "rata": round(sum(xs) / n, 3),
                "median": round(xs[n // 2], 3), "maks": round(xs[-1], 3)}

    kat = {}
    for r in bersih:
        for p in r["pola"]:
            d = kat.setdefault(p["kategori"], {"mulai": [], "selesai": [], "durasi": [], "bobot": []})
            d["mulai"].append(p["mulai_rel"]); d["selesai"].append(p["selesai_rel"])
            d["durasi"].append(p["durasi_rel"]); d["bobot"].append(p["bobot"])
    kategori_stat = {k: {m: stat(v[m]) for m in v} for k, v in kat.items()}

    per_jenis = {}
    for r in bersih:
        per_jenis.setdefault(r["jenis"], 0)
        per_jenis[r["jenis"]] += 1

    return {"versi": VERSI, "n": len(bersih), "dibuang": dibuang,
            "per_jenis": per_jenis, "kategori": kategori_stat}
