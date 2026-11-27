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
                       r"rompi|sarung tangan|spanduk|rambu|p3k|pagar sementara|mobilisasi|pembersihan|"
                       r"dokumentasi|pengukuran|uitzet|sewa|administrasi|papan proyek"),
    ("Bongkaran", r"bongkar|pembongkaran|membongkar"),
    ("Galian / urugan tanah", r"galian|gali |urugan|urug |timbun|pemadatan|tanah|pasir urug|sirtu|buangan"),
    ("Pondasi", r"pondasi|footplat|foot ?plat|tapak|strauss|bor ?pile|pancang|cerucuk|batu kosong|aanstamping|anstamping"),
    ("Beton bertulang", r"beton|sloof|kolom|balok|ring ?balk|plat lantai|pelat|cor|pembesian|besi beton|"
                        r"bekisting|begisting|fc ?= ?|k-?\d{3}|readymix|ready ?mix"),
    ("Pasangan dinding", r"pas(angan)?\.? ?(bata|batu|dinding|rollag|roster|bata ?ringan|hebel|batako)|dinding|"
                         r"bata|batako|rollag"),
    ("Plesteran / acian", r"plester|aci|acian|benangan|sponengan|skoning"),
    ("Lantai / keramik", r"keramik|granit|tegel|lantai|rabat|screed|flooring|homogenous|homogeneous|plint"),
    ("Kusen / pintu / jendela", r"kusen|pintu|jendela|daun pintu|daun jendela|boven|kaca|railing|roster|folding"),
    ("Kunci / penggantung", r"kunci|engsel|grendel|hak angin|door ?closer|handle|penggantung"),
    ("Rangka atap / kuda-kuda", r"kuda-?kuda|rangka atap|gording|kaso|usuk|reng|baja ringan|truss|nok"),
    ("Penutup atap", r"atap|genteng|spandek|spandeck|seng|asbes|bubungan|nok |talang|lisplank|listplank|lisplang"),
    ("Plafon", r"plafon|plafond|gypsum|gipsum|grc|kalsiboard|calsiboard|hollow"),
    ("Pengecatan", r"cat |pengecatan|mengecat|plamir|plamur|meni|waterproof"),
    ("Sanitasi / plumbing", r"sanitair|sanitasi|closet|kloset|wastafel|urinoir|kran|keran|pipa|septic|septik|"
                            r"resapan|wc|floor ?drain|bak |air bersih|air kotor|drainase plumbing"),
    ("Listrik / elektrikal", r"listrik|lampu|saklar|sakelar|stop ?kontak|instalasi (titik|listrik)|kabel|mcb|"
                             r"panel|grounding|penangkal petir|arde|titik "),
    ("Drainase / saluran luar", r"saluran|drainase|gorong|u-?ditch|uditch|buis|got|selokan|bak kontrol"),
    ("Pekerjaan jalan / paving", r"paving|rabat beton jalan|lpa|lpb|agregat|aspal|hotmix|lataston|prime coat|"
                                 r"tack coat|base course|perkerasan|kanstin|kansteen|kerb"),
    ("Taman / lansekap", r"taman|rumput|tanaman|lansekap|landscape|planter"),
    ("Finishing / lain-lain", r"finishing|pembersihan akhir|akhir"),
]
_KATEGORI_RE = [(nama, re.compile(pola, re.I)) for nama, pola in KATEGORI]

# Jenis bangunan dari nama paket (hanya untuk mengelompokkan proyek sejenis; nama paket tidak disimpan).
JENIS_BANGUNAN = [
    ("Jalan", r"\bjalan\b|ruas|hotmix|aspal|peningkatan jalan|rigid"),
    ("Jembatan / box culvert", r"jembatan|box culvert|gorong-gorong besar"),
    ("Drainase / irigasi", r"drainase|irigasi|saluran|normalisasi|senderan|talud|bronjong|embung|bendung"),
    ("Sekolah", r"sekolah|\bsd\b|\bsmp\b|\bsma\b|\bsmk\b|\bpaud\b|\btk\b|ruang kelas|rkb|perpustakaan"),
    ("Kesehatan", r"puskesmas|pustu|posyandu|rumah sakit|\brsud\b|poskesdes|klinik"),
    ("Gedung kantor", r"kantor|gedung|balai|aula|pendopo|rupatama"),
    ("Ibadah", r"masjid|musholla|mushola|gereja|pura|vihara|klenteng"),
    ("Pasar / ekonomi", r"pasar|kios|los |ruko"),
    ("Rumah / hunian", r"rumah|hunian|rutilahu|rtlh|bedah rumah"),
    ("Olahraga / umum", r"lapangan|gor|stadion|tribun|gedung olahraga"),
    ("Air minum / sanitasi", r"air minum|spam|mck|ipal|sumur bor|reservoir|sanitasi"),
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
        "rencana_kum": [round(x, 3) for x in rk],
        "realisasi_kum": real_kum,
        "pola": pola,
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
    for r in ringkasan_list:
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
