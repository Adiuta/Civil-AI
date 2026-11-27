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
                       r"smkk?|bpjs|masker|covid|alat pelindung|\bapd\b|harnes|sanitazer|sanitizer|"
                       r"identitas pekerja|\bkip\b|pemindahan layanan|asuransi"),
    ("Bongkaran", r"bongkar|pembongkaran|membongkar"),
    ("Bangunan & ornamen tradisional Bali", r"batu candi|paras|karang (manuk|simbar|asti|boma|gajah|tapel)|murda|"
                                            r"celedu|ukiran|ornamen|patra|pepalihan|candi bentar|arca|"
                                            r"tempelan batu|pelinggih|padma|tugu karang|batu tabas|batu hitam|"
                                            r"\bsaka\b|\bbale\b|parbha|canggahwang|petaka|waton|grantangan|"
                                            r"ring ?- ?ring|pemugbug|\bijuk\b|tatab|kamper ekspose"),
    ("Galian / urugan tanah", r"galian|gali |urugan|urug |timbun|pemadatan|tanah|pasir urug|sirtu|buangan"),
    ("Pondasi", r"pondasi|fondasi|footplat|foot ?plat|tapak|strauss|bor ?pile|pancang|cerucuk|batu kosong|"
                r"aanstamping|anstamping|batu belah|\bsendi\b"),
    ("Beton bertulang", r"beton|sloof|kolom|balok|ring ?balk|plat lantai|pelat|\bcor\b|pembesian|besi|wire ?mesh|"
                        r"bekisting|begisting|begesting|f'?c ?=? ?\d|k-?\d{3}|readymix|ready ?mix|1 ?: ?2 ?: ?3|"
                        r"pengresek|lantai kerja|praktis"),
    ("Pasangan dinding", r"pas(angan)?\.? ?(bata|batu|dinding|rollag|roster|bata ?ringan|hebel|batako)|dinding|"
                         r"bata|batako|rollag|gedeg|tembok"),
    ("Plesteran / acian", r"plester|\baci\b|acian|benangan|berapen"),
    ("Lantai / keramik", r"keramik|granit|tegel|lantai|rabat|screed|flooring|hardener|homogenous|homogeneous|plint|"
                         r"\bubin\b|\bramp\b|\bram\b|karpet|nou?sing"),
    ("Kusen / pintu / jendela", r"kusen|pintu|jendela|daun pintu|daun jendela|boven|kaca|railing|reiling|roster|"
                                r"folding|ventilasi|espan?o(g)?le|reil+ing|grill|teralis|over ?spaning|skoneng|sponeng|"
                                r"rolling door|partisi|^(p|j|pj|bv|f|c|w)\d{1,2}\b"),
    ("Kunci / penggantung", r"kunci|engsel|grendel|hak angin|kait angin|door ?closer|handle|penggantung"),
    ("Rangka atap / kuda-kuda", r"kuda-?kuda|rangka atap|gording|kaso|usuk|\breng\b|baja ringan|truss"),
    ("Penutup atap", r"atap|genteng|spandek|spandeck|\bseng\b|asbes|bubungan|\bnok\b|talang|lisplank|listplank|"
                     r"lisplang|kalsi ?plank"),
    ("Plafon", r"plafon|plafond|plapon|langit ?- ?langit|\blist\b|gypsum|gipsum|grc|kalsiboard|calsiboard|hollow|peredam"),
    ("Pengecatan", r"\bcat\b|pengs?ecatan|mengecat|plamir|plamur|meni|waterpro+f|coating|polituran|pelitur|vernis"),
    ("Sanitasi / plumbing", r"sanitair|sanitasi|closet|kloset|toilet|wastafel|washtafel|urinoir|kran|keran|pipa|"
                            r"septic|septik|resapan|\bwc\b|floor ?drain|\bbak\b|air bersih|air kotor|air bekas|"
                            r"air hujan|shower|ember|gayung|dispenser sabun|gasket|instalasi air"),
    ("Listrik / elektrikal", r"listrik|lampu|saklar|sakelar|stop ?kontak|instalasi (titik|listrik)|kabel|mcb|"
                             r"panel|grounding|penangkal petir|\barde\b|titik |potocell|photocell|\bled\b|"
                             r"kontaktor|volt ?ampere|exh?aust|sound|speaker|speker|testing|commisioning"),
    ("Drainase / saluran luar", r"saluran|drainase|gorong|u-?ditch|uditch|buis|\bgot\b|selokan|bak kontrol"),
    ("Pekerjaan jalan / paving", r"paving|rabat beton jalan|\blpa\b|\blpb\b|agregat|aspal|hotmix|lataston|"
                                 r"prime coat|tack coat|base course|perkerasan|kanstin|kansteen|kanstein|kerb"),
    ("Taman / lansekap", r"taman|rumput|tanaman|lansekap|landscape|planter|pohon|area bermain|wahana|"
                         r"air mancur|play ?ground|skate"),
    ("Perlengkapan / interior / signage", r"foto|bingkai|lambang|garuda|tiang bendera|back ?dr?oop|back ?drop|"
                                          r"pantry|meja|tulisan|huruf timbul|nomenclatur|nomenklatur|pelakat|"
                                          r"plakat|petunjuk|evakuasi|signage|stoper|furnitur|mebel"),
    ("Servis / perbaikan", r"servis|service|perbaikan|reparasi|retak|existing|pergantian"),
    ("Finishing / lain-lain", r"finishing|pembersihan akhir|akhir"),
]
_KATEGORI_RE = [(nama, re.compile(pola, re.I)) for nama, pola in KATEGORI]

# Jenis bangunan dari nama paket (hanya untuk mengelompokkan proyek sejenis; nama paket tidak disimpan).
JENIS_BANGUNAN = [
    ("Pasar / ekonomi", r"pasar|kios|\blos\b|ruko"),
    ("Kesehatan", r"puskesmas|pustu|posyandu|rumah sakit|\brsud\b|poskesdes|klinik|jenazah|jenasah|kesehatan"),
    ("Sekolah", r"sekolah|\bsdn?\b|\bsmpn?\b|\bsman?\b|\bsmkn?\b|\bpaud\b|\btk\b|ruang kelas|\brkb\b|"
                r"perpustakaan|laboratorium|pendidikan|satap|korwil"),
    ("Ibadah", r"masjid|musholla|mushola|gereja|\bpura\b|vihara|klenteng|tempat suci|tempat ibadah|pelinggih"),
    ("Jalan", r"(peningkatan|pembangunan|rehabilitasi|pemeliharaan|pelebaran|ruas|rekonstruksi) jalan|"
              r"jalan (lingkungan|desa|usaha tani|setapak|poros)|hotmix|aspal|rigid pavement|lapen"),
    ("Jembatan / box culvert", r"jembatan|box culvert"),
    ("Drainase / irigasi", r"drainase|irigasi|saluran|normalisasi|senderan|talud|bronjong|embung|bendung"),
    ("Taman / ruang publik", r"taman|alun|ruang terbuka|\brth\b|playground|skate ?park"),
    ("Olahraga", r"lapangan|\bgor\b|stadion|tribun|olahraga|volley|voli"),
    ("Pagar / gapura", r"\bpagar\b|gapura|candi bentar|penyengker"),
    ("Rumah / hunian", r"rumah (jabatan|dinas|negara|tinggal|warga)|hunian|rutilahu|rtlh|bedah rumah"),
    ("Air minum / sanitasi", r"air minum|\bspam\b|\bmck\b|ipal|sumur bor|reservoir"),
    ("Gedung kantor / umum", r"kantor|gedung|balai|aula|pendopo|rupatama|samsat|arsip|bpkad|distan|dinas|bmn|"
                      r"tempat kerja"),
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
        kol_lab = next((c for c in range(1, 5) if isinstance(ws.cell(r, c).value, str)
                        and _bersih(ws.cell(r, c).value) not in ("", ":")), None)
        lab = _bersih(ws.cell(r, kol_lab).value).upper().rstrip(" :") if kol_lab else ""
        if lab in ("NO", "NO.", "NOMOR") or lab.startswith(("URAIAN", "JENIS PEKERJAAN")):
            break  # sudah masuk tabel
        if not lab:
            lanjut = _bersih(ws.cell(r, 6).value)
            if terakhir and lanjut and isinstance(hasil.get(terakhir), str) and not lanjut.upper().startswith("MINGGU"):
                hasil[terakhir] += " " + lanjut  # judul paket yang ditulis beberapa baris
            continue
        terakhir = None
        nilai = None
        for c in range(kol_lab + 1, kol_lab + 8):
            v = ws.cell(r, c).value
            if v not in (None, "", ":") and _bersih(v) not in (":",):
                nilai = re.sub(r"^:\s*", "", v) if isinstance(v, str) else v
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


_NOMOR = re.compile(r"^(?:[a-z]{1,2}|\d{1,3}|[ivx]{1,5})[.)]?$|^0$|^-$", re.I)


def _nama(c, d_, parent):
    """Nama item: kolom C, atau kolom D bila C hanya nomor/kosong ('0', 'a.', '-'); sub-item diberi induknya."""
    tc, td = _bersih(c), _bersih(d_)
    if (not tc or _NOMOR.match(tc)) and td and not _NOMOR.match(td):
        td = re.sub(r"^Pek\.\s*", "", td)
        return f"{parent} - {td}" if parent else td
    return tc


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
        return _baca_mingguan_kolom(ws)
    if any(blok[j][0] <= blok[j - 1][0] for j in range(1, len(blok))):  # label minggu salah salin (MINGGU I 2x)
        blok = [(blok[0][0] + j, c) for j, (_, c) in enumerate(blok)]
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
            elif _bersih(c3) and not _NOMOR.match(_bersih(c3)):
                parent = _bersih(c3)
            continue
        nm = _nama(c3, d_, parent)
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


# Nama sheet laporan mingguan yang dijumpai: "Mingguan", "Mingguan add", "Mingguan 1..15", "Ming", "Ming Add",
# "Ming CCO", "M (1)".."M (9)", "lap Minggu 1", "WEEK", "MINGGUAN MC-1".
_RX_MINGGUAN = re.compile(r"^(MINGGUAN|MING\b|M ?\(\d+\)$|LAP\.? ?MINGGU|LAPORAN MINGGU|WEEK)")


def _urut_sheet(k):
    """Urutan sheet mingguan: yang bernomor diurutkan menurut angkanya (M (2) sebelum M (10)), sheet lanjutan
    (ADD / CCO / MC-1) sesudah sheet pokok."""
    m = re.search(r"(\d+)", k)
    lanjut = any(x in k for x in ("ADD", "CCO", "MC"))
    return (lanjut, int(m.group(1)) if m and not lanjut else 0, k)


def _angka(v):
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", "."))
    except (TypeError, ValueError):
        return None


def _baca_mingguan_kolom(ws):
    """Pembaca cadangan berbasis JUDUL KOLOM untuk susunan lain:
      - satu sheet per minggu: ... | VOLUME | BOBOT | S/D MINGGU LALU | MINGGU INI | S/D MINGGU INI | ...
      - blok 'Minggu ke N' berulang: VOLUME MINGGU LALU | VOLUME MINGGU INI | VOLUME S.D. MINGGU INI | ...
    Realisasi kumulatif dihitung dari item: sum(bobot x min(1, volume s/d minggu ini / volume kontrak))."""
    import buat_laporan as bl
    r_b, kb = _kol_bobot(ws)
    if not r_b:
        return {}, []
    maxc = min(ws.max_column, 300)
    judul = {c: " ".join(_bersih(ws.cell(r, c).value).upper() for r in range(max(1, r_b - 3), r_b + 4))
             for c in range(1, maxc + 1)}
    sd = re.compile(r"S\s*[/.]?\s*D\.?\s|S\.D\.?|SAMPAI")
    ini = [c for c, t in judul.items() if re.search(r"MINGGU\s+INI", t) and not sd.search(t)
           and "LALU" not in t and c != kb]
    if not ini:
        return {}, []
    kol_sd = {}
    for c in ini:
        for cc in range(c + 1, c + 4):
            if re.search(r"MINGGU\s+INI", judul.get(cc, "")) and sd.search(judul.get(cc, "")):
                kol_sd[c] = cc
                break
    kol_vol = next((c for c, t in sorted(judul.items()) if "VOLUME" in t and c < kb), None)
    kol_ur = next((c for c, t in sorted(judul.items()) if "URAIAN" in t or "JENIS PEKERJAAN" in t), 3)
    # nomor minggu: label 'Minggu ke' di atas tiap blok, atau nomor di kepala / nama sheet
    nomor = []
    for c in ini:
        n = None
        for r in range(1, r_b):
            for cc in range(max(1, c - 3), c + 3):
                t = _bersih(ws.cell(r, cc).value).upper()
                if t.startswith("MINGGU KE"):
                    sisa = (t[9:] + " " + _bersih(ws.cell(r, cc + 1).value).upper()).strip(" :")
                    m = re.match(r"(\d+)", sisa)
                    if m:
                        n = int(m.group(1))
                    else:
                        w = sisa.split(" ")[0] if sisa else ""
                        n = bl.ROMAWI.index(w) if bl.is_romawi(w) else None
                if n:
                    break
            if n:
                break
        nomor.append(n)
    if len(ini) == 1 and not nomor[0]:
        m = re.search(r"(\d+)", ws.title)
        nomor[0] = int(m.group(1)) if m else 1
    if not all(nomor) or any(nomor[j] <= nomor[j - 1] for j in range(1, len(nomor))):
        nomor = [(nomor[0] or 1) + j for j in range(len(ini))]

    hasil = {n: {"dikerjakan": [], "total": 0.0, "rencana": None} for n in nomor}
    item, parent, ada = [], None, False
    for r in range(r_b + 1, ws.max_row + 1):
        teks = " ".join(_bersih(ws.cell(r, c).value).upper() for c in range(1, kb + 1))
        if "JUMLAH" in teks:
            break
        bobot = _angka(ws.cell(r, kb).value)
        nm = next((_bersih(ws.cell(r, c).value) for c in range(kol_ur, kol_ur + 4)
                   if isinstance(ws.cell(r, c).value, str) and _bersih(ws.cell(r, c).value) not in ("", ":")
                   and not _NOMOR.match(_bersih(ws.cell(r, c).value))), "")
        if not bobot or bobot <= 0 or not nm:
            if nm:
                parent = nm
            continue
        nama = f"{parent} - {nm}" if parent and ws.cell(r, kol_ur).value in (None, "") else nm
        item.append({"jenis": "item", "nama": nama, "bobot": bobot})
        vol = _angka(ws.cell(r, kol_vol).value) if kol_vol else None
        for n, c in zip(nomor, ini):
            v_ini = _angka(ws.cell(r, c).value)
            if v_ini and v_ini > 0:
                hasil[n]["dikerjakan"].append(nama)
            v_sd = _angka(ws.cell(r, kol_sd[c]).value) if c in kol_sd else None
            if v_sd is not None and vol:
                hasil[n]["total"] += bobot * max(0.0, min(1.0, v_sd / vol)); ada = True
    if not ada:
        return {}, item
    # rencana (sheet satu minggu): baris berlabel RENCANA -> angka terakhir di baris itu
    if len(ini) == 1:
        for r in range(r, min(r + 15, ws.max_row) + 1):
            isi = [ws.cell(r, c).value for c in range(1, maxc + 1)]
            if any(isinstance(v, str) and "RENCANA" in v.upper() for v in isi):
                angka = [x for x in (_angka(v) for v in isi if not isinstance(v, str)) if x is not None]
                if angka:
                    hasil[nomor[0]]["rencana"] = angka[-1]
                    break
    for h in hasil.values():
        h["total"] = round(h["total"], 4)
    return hasil, item


def baca_untuk_belajar(path):
    """Pembaca TOLERAN untuk laporan fisik format lama/baru (dengan atau tanpa sheet Database). Cukup sheet
    'Mingguan*' (realisasi per item per minggu) + sheet TS bila ada (rencana). Hasil berbentuk sama dengan
    buat_laporan.baca_laporan_fisik sejauh yang diperlukan ringkas_proyek()."""
    import openpyxl
    import buat_laporan as bl
    wb = openpyxl.load_workbook(path, data_only=True, keep_links=False)  # tautan eksternal tak diperlukan (& rusak)
    nama = {s.strip().upper(): s for s in wb.sheetnames}
    mg = sorted((k for k in nama if _RX_MINGGUAN.match(k) and "HARIAN" not in k), key=_urut_sheet)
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
    teks_jenis = " ".join(_bersih(v) for k, v in kp.items()
                          if any(x in k for x in ("PEKERJ", "KEGIATAN", "PAKET", "LOKASI", "PROGRAM"))
                          and isinstance(v, str))
    return {
        "pekerjaan": teks_jenis or _bersih(_cari(kp, "PEKERJ", "KEGIATAN", "PAKET")),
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

    def kumpul(daftar):
        kat = {}
        for r in daftar:
            for p in r["pola"]:
                d = kat.setdefault(p["kategori"], {"mulai": [], "selesai": [], "durasi": [], "bobot": []})
                d["mulai"].append(p["mulai_rel"]); d["selesai"].append(p["selesai_rel"])
                d["durasi"].append(p["durasi_rel"]); d["bobot"].append(p["bobot"])
        return {k: {m: stat(v[m]) for m in v} for k, v in kat.items()}

    kategori_stat = kumpul(bersih)
    jenis_kategori = {j: kumpul([r for r in bersih if r["jenis"] == j]) for j in {r["jenis"] for r in bersih}}

    # bentuk kurva S rata-rata (rencana & realisasi) di 11 titik waktu 0, 10%, ..., 100%
    def titik(kum):
        kum = [x for x in kum if x is not None]
        if len(kum) < 2:
            return None
        n, out = len(kum), []
        for i in range(11):
            t = i / 10 * n  # minggu ke-t (0..n), interpolasi linear dari 0% di t=0
            k = int(t)
            a = kum[k - 1] if k >= 1 else 0.0
            b = kum[k] if k < n else kum[-1]
            out.append(a + (b - a) * (t - k) if k < n else kum[-1])
        return out

    def rata_kurva(kunci, daftar):
        ks = [x for x in (titik(r.get(kunci) or []) for r in daftar) if x]
        return [round(sum(k[i] for k in ks) / len(ks), 2) for i in range(11)] if ks else None

    per_jenis = {}
    for r in bersih:
        per_jenis.setdefault(r["jenis"], 0)
        per_jenis[r["jenis"]] += 1

    return {"versi": VERSI, "n": len(bersih), "dibuang": dibuang,
            "per_jenis": per_jenis, "kategori": kategori_stat, "jenis_kategori": jenis_kategori,
            "kurva_rencana": rata_kurva("rencana_kum", bersih), "kurva_realisasi": rata_kurva("realisasi_kum", bersih),
            "deviasi_akhir": stat([r.get("deviasi_akhir") for r in bersih])}


# ----------------------------------------------------------------- bank pola bawaan aplikasi
NAMA_BANK = "bank_pola_jadwal.json"
MIN_N = 3  # pola dipakai/dirilis hanya bila berasal dari >= 3 proyek (tidak bisa ditelusuri ke satu proyek)
_BANK = None


def path_bank():
    import os
    import sys
    akar = getattr(sys, "_MEIPASS", None) or os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(akar, "template", NAMA_BANK)


def untuk_rilis(bank, sumber=""):
    """Bank hasil gabung() -> versi yang dibundel di aplikasi: hanya statistik gabungan dari >= MIN_N proyek.
    Daftar proyek yang dibuang (berisi penanda), jenis/kategori dengan proyek < MIN_N, dan nilai min/maks
    (bisa berasal dari satu proyek) tidak ikut."""
    def ringkas(kat):
        out = {}
        for k, v in kat.items():
            if not v.get("mulai") or v["mulai"]["n"] < MIN_N:
                continue
            out[k] = {m: {"n": s["n"], "median": s["median"], "rata": s["rata"]} for m, s in v.items() if s}
        return out
    jk = {j: ringkas(v) for j, v in bank.get("jenis_kategori", {}).items()
          if bank.get("per_jenis", {}).get(j, 0) >= MIN_N}
    return {
        "versi": VERSI,
        "keterangan": "Pola jadwal hasil belajar dari laporan fisik yang sudah selesai (anonim, statistik gabungan). "
                      "mulai/selesai/durasi relatif terhadap durasi proyek (0 = awal, 1 = akhir); bobot dalam %.",
        "sumber": sumber,
        "n_proyek": bank["n"],
        "per_jenis": {j: n for j, n in bank.get("per_jenis", {}).items() if n >= MIN_N},
        "kategori": ringkas(bank["kategori"]),
        "jenis_kategori": {j: v for j, v in jk.items() if v},
        "kurva_rencana": bank.get("kurva_rencana"),
        "kurva_realisasi": bank.get("kurva_realisasi"),
        "deviasi_akhir_median": (bank.get("deviasi_akhir") or {}).get("median"),
        **({"ts_aturan": bank["ts_aturan"]} if bank.get("ts_aturan") else {}),
    }


def muat_bank(path=None):
    """Bank pola bawaan (template/bank_pola_jadwal.json); None bila tidak ada/rusak (jadwal memakai aturan lama)."""
    global _BANK
    import json
    p = path or path_bank()
    if path is None and _BANK is not None:
        return _BANK or None
    try:
        with open(p, encoding="utf-8") as f:
            b = json.load(f)
    except (OSError, ValueError):
        b = {}
    if path is None:
        _BANK = b
    return b or None


def _stat_kategori(k, jenis=None, bank=None):
    bank = bank if bank is not None else muat_bank()
    if not bank:
        return None
    if jenis:
        s = bank.get("jenis_kategori", {}).get(jenis, {}).get(k)
        if s and s.get("mulai", {}).get("n", 0) >= MIN_N:
            return s
    s = bank.get("kategori", {}).get(k)
    return s if s and s.get("mulai", {}).get("n", 0) >= MIN_N else None


def kurva_target(n_minggu, jenis=None, bank=None):
    """Kurva S (kumulatif %, minggu 1..n) hasil belajar: rata-rata REALISASI proyek yang sudah selesai, diskalakan
    ke 100 % di minggu terakhir. None bila bank tidak ada. (Kurva per jenis bangunan sudah diuji: tidak lebih
    akurat dari kurva gabungan dengan data saat ini, jadi `jenis` belum dipakai.)"""
    bank = bank if bank is not None else muat_bank()
    if not bank or n_minggu < 2:
        return None
    k = bank.get("kurva_realisasi")
    if not k or len(k) != 11 or not k[-1]:
        return None
    k = [v * 100 / k[-1] for v in k]
    out = []
    for w in range(1, n_minggu + 1):
        t = w / n_minggu * 10
        i = int(t)
        out.append(k[10] if i >= 10 else k[i] + (k[i + 1] - k[i]) * (t - i))
    return [round(v, 3) for v in out]


def urutan(nama, jenis=None, bank=None, cadangan=None):
    """Kunci urut lapangan sebuah item (median minggu mulai relatif kategori-nya). Item yang di lapangan biasanya
    lebih dulu dikerjakan mendapat nilai lebih kecil. `cadangan` dipakai bila nama tak dikenali (mis. nama induk)."""
    k = kategori(nama)
    if k == "Lain-lain" and cadangan:
        k = kategori(cadangan)
    s = _stat_kategori(k, jenis, bank)
    return s["mulai"]["median"] if s else 0.5


# ----------------------------------------------------------------- belajar dari Time Schedule buatan pengawas
SHEET_MC0 = ("MC O", "MC-0", "MC0", "MC 0", "MC.O", "MC.0")


def _contoh_ts(path):
    """(rencana per item TS, baris MC-0 untuk disusun ulang, jumlah minggu) dari satu file laporan fisik."""
    import openpyxl
    import baca_rab as br
    import jadwal as jd
    ts = jd.baca_ts(path)
    wb = openpyxl.load_workbook(path, read_only=True)
    nama = next((n for n in wb.sheetnames if n.strip().upper() in SHEET_MC0), None)
    wb.close()
    if not nama:
        raise RuntimeError("sheet MC-0 tidak ada")
    rab = br.baca(path, sheet=nama)
    it = [b for b in ts["baris"] if b.get("jenis") in ("item", "subitem") and b.get("bobot") and any(b["mg"])]
    return it, rab, len(ts["minggu"])


def _kecocokan(contoh, aturan):
    """% bobot yang jatuh di minggu yang sama dengan TS contoh (rata-rata antarproyek)."""
    import jadwal as jd
    hasil = []
    for it, rab, N in contoh:
        b = jd.susun(jd.baris_dari_rab(rab), N, pakai_bank=False, aturan=aturan)
        gen = [x for x in b if x["jenis"] in ("item", "subitem") and x.get("bobot")]
        if len(gen) != len(it):
            continue
        hasil.append(sum(sum(min(jd.sebaran(g, N).get(w + 1, 0), u["mg"][w] or 0) for w in range(N))
                         for g, u in zip(gen, it)))
    return sum(hasil) / len(hasil) if hasil else 0.0


def belajar_ts(paths, log=print):
    """Pelajari cara pengawas menyusun Time Schedule dari file laporan fisik (sheet TS + MC-0). -> aturan susun
    {k3_mgg, ambang_2mgg, maks_mgg, n_acuan, jeda/campur bangunan & dagang} atau None bila contoh < MIN_N.
    Hanya parameter umum yang disimpan (tanpa nama/isi proyek)."""
    import itertools
    import re as _re
    import statistics as st
    import jadwal as jd
    contoh = []
    for p in paths:
        try:
            contoh.append(_contoh_ts(p))
        except Exception as e:  # noqa: BLE001
            log(f"  lewati {p}: {e}")
    if len(contoh) < MIN_N:
        log(f"  contoh TS {len(contoh)} (< {MIN_N}): tidak dipelajari")
        return None
    k3 = [sum(1 for v in u["mg"] if v) for it, _, _ in contoh for u in it
          if _re.search(r"SMKK|\bK3\b|KESELAMATAN|SAFETY|APD|HELM|ROMPI|SEPATU", u["uraian"].upper())]
    dasar = {"k3_mgg": int(st.median(k3)) if k3 else 1, "maks_mgg": 2,
             "n_acuan": int(st.median(N for _, _, N in contoh))}
    dagang = [c for c in contoh if jd.per_dagang([x for x in jd.baris_dari_rab(c[1]) if x["jenis"] in
                                                  ("item", "subitem") and x.get("bobot")])]
    bangunan = [c for c in contoh if c not in dagang]
    terbaik = dict(dasar, ambang_2mgg=12, jeda_bangunan=0.2, campur_bangunan=0.3, jeda_dagang=0.1, campur_dagang=0.7)
    for ambang in (8, 12, 16, 24):
        for kel, kj, kc in ((bangunan, "jeda_bangunan", "campur_bangunan"), (dagang, "jeda_dagang", "campur_dagang")):
            if not kel:
                continue
            calon = []
            for jf, cp in itertools.product((0.1, 0.2, 0.3, 0.4), (0.1, 0.3, 0.5, 0.7, 0.9)):
                a = dict(terbaik, ambang_2mgg=ambang, **{kj: jf, kc: cp})
                calon.append((_kecocokan(kel, a), jf, cp))
            skor, jf, cp = max(calon)
            terbaik_kel = dict(terbaik, ambang_2mgg=ambang, **{kj: jf, kc: cp})
            if _kecocokan(contoh, terbaik_kel) >= _kecocokan(contoh, terbaik):
                terbaik = terbaik_kel
    skor = _kecocokan(contoh, terbaik)
    log(f"  belajar dari {len(contoh)} TS ({len(bangunan)} per bangunan, {len(dagang)} per jenis pekerjaan): "
        f"bobot di minggu yang sama dengan TS contoh {skor:.0f}%")
    return dict(terbaik, n_ts=len(contoh), cocok=round(skor, 1))


def main():
    """CLI: belajar dari folder laporan fisik -> bank pola untuk dibundel.
    python pola_jadwal.py FOLDER [--keluar ../template/bank_pola_jadwal.json]
        [--ts FILE ...]   file laporan fisik berisi TS buatan pengawas (sheet TS + MC-0) -> aturan susun jadwal
    FOLDER '-' = pakai bank yang ada, hanya perbarui aturan TS."""
    import argparse
    import glob
    import json
    import os
    ap = argparse.ArgumentParser()
    ap.add_argument("folder")
    ap.add_argument("--keluar", default=path_bank())
    ap.add_argument("--ts", nargs="*", default=[])
    a = ap.parse_args()
    if a.folder == "-":
        b = muat_bank(a.keluar) or {}
        if a.ts:
            b["ts_aturan"] = belajar_ts(a.ts) or b.get("ts_aturan")
        with open(a.keluar, "w", encoding="utf-8") as f:
            json.dump(b, f, ensure_ascii=False, indent=1)
        print(f"aturan TS diperbarui -> {a.keluar}")
        return
    ringkasan = []
    for f in sorted(glob.glob(os.path.join(a.folder, "**", "*.xls*"), recursive=True)):
        try:
            r = ringkas_proyek(baca_untuk_belajar(f))
            if r:
                ringkasan.append(r)
            print("OK  ", os.path.basename(f))
        except Exception as e:  # noqa: BLE001
            print("LEWAT", os.path.basename(f), "-", e)
    g = gabung(ringkasan)
    if a.ts:
        g["ts_aturan"] = belajar_ts(a.ts)
    b = untuk_rilis(g, sumber=f"{len(ringkasan)} laporan terbaca")
    with open(a.keluar, "w", encoding="utf-8") as f:
        json.dump(b, f, ensure_ascii=False, indent=1)
    print(f"bank pola: {b['n_proyek']} proyek -> {a.keluar}")


if __name__ == "__main__":
    main()
