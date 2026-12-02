#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Buat Kurva S: sheet TS (time schedule + kurva S rencana) dari MC-0, memakai sheet TS template laporan fisik.

- Baris item mengikuti MC-0 (grup / sub-grup / induk / item / sub-item): uraian, volume, satuan, nilai, bobot.
- Kolom minggu = jumlah minggu kalender Senin–Minggu dari tgl SPMK selama waktu pelaksanaan (kolom disisip /
  dihapus di dalam blok sehingga rumus RENCANA / KOMULATIF dan grafik kurva S ikut menyesuaikan).
- Bobot rencana per minggu = angka biasa (bisa dikoreksi langsung di Excel); rencana & kumulatif tetap rumus.
- Kop & tanda tangan diisi dari data kontrak lalu dibekukan jadi nilai: sheet TS berdiri sendiri sehingga bisa
  disimpan sebagai file baru atau ditambahkan ke file MC-0 / laporan fisik mana pun.

CLI:
    python kurva_s.py --jadwal jadwal.json --output "KURVA S.xlsx" [--gabung-ke FILE] [--mesin excel|libre]
    python kurva_s.py --mc0 MC0.xlsx [--sheet "MC O"] --mulai 2026-06-05 --waktu 90 --output "KURVA S.xlsx"
jadwal.json = {"minggu": [[no, "YYYY-MM-DD", "YYYY-MM-DD"], ...], "baris": [...jadwal.baris_dari_rab + mulai,
              durasi], "data": {data kontrak}, "pemeliharaan": 180}
"""
import json
import os
import shutil
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import jadwal as jd  # noqa: E402
import laporan_lengkap as ll  # noqa: E402

SHEET = "TS"
BULAN = ["", "JANUARI", "FEBRUARI", "MARET", "APRIL", "MEI", "JUNI", "JULI", "AGUSTUS", "SEPTEMBER", "OKTOBER",
         "NOVEMBER", "DESEMBER"]
KOL_MINGGU = 12  # L: minggu ke-1 di template
N_TEMPLATE = 18  # L..AC


def tgl_id(d):
    return f"{d.day} {BULAN[d.month]} {d.year}"


BALOK = "\u2588"


def _isi_realisasi(k, real, link, b_jumlah2, kol_akhir, minggu, grafik):
    """Baris REALISASI (per minggu, kumulatif) & DEVIASI dari Laporan Mingguan. Minggu tanpa isian 'dalam minggu
    ini' = kosong; grafik memakai baris bantu (#N/A) supaya garis realisasi berhenti di minggu terakhir."""
    L = ll.openpyxl.utils.get_column_letter
    rp, rk, rd, ren = b_jumlah2 + 3, b_jumlah2 + 4, b_jumlah2 + 5, b_jumlah2 + 2
    rb = b_jumlah2 + 25  # baris bantu grafik, di luar area cetak
    K = KOL_MINGGU - 1
    S, r1, r2 = real.get("sheet"), real.get("r1"), real.get("r2")
    tampil, bantu = [0], [0]
    for n, _, _ in minggu:
        info = (real.get("blok") or {}).get(n)
        if link and info and S and r1 and r2:
            cnt = f"COUNT({ll.sel(S, info['dalam'], r1)}:{L(info['dalam'])}{r2})"
            ref = ll.sel(S, info["kum"][1], info["kum"][0])
            tampil.append(f'=IF({cnt}=0," ",{ref})')
            bantu.append(f"=IF({cnt}=0,NA(),{ref})")
        else:
            v = (real.get("nilai") or {}).get(n)
            tampil.append(round(v, 3) if isinstance(v, (int, float)) else None)
            bantu.append(round(v, 3) if isinstance(v, (int, float)) else "=NA()")
    k.tulis_baris(SHEET, rk, K, tampil)
    k.tulis_baris(SHEET, rb, K, bantu)
    k.tulis(SHEET, rb, 5, "data grafik realisasi (jangan dihapus)")
    per, dev = [], []
    for w in range(len(minggu)):
        c = L(KOL_MINGGU + w)
        cp = L(KOL_MINGGU + w - 1)
        per.append(f'=IF(ISNUMBER({c}{rk}),{c}{rk}-N({cp}{rk})," ")')
        dev.append(f'=IF(ISNUMBER({c}{rk}),{c}{rk}-{c}{ren}," ")')
    k.tulis_baris(SHEET, rp, KOL_MINGGU, per)
    k.tulis_baris(SHEET, rd, KOL_MINGGU, dev)
    for nm in grafik:
        try:
            k.seri_grafik(SHEET, nm, rk, rb, K, kol_akhir)
        except Exception:  # noqa: BLE001
            pass


def _skala_hitam(k, kol, calon, r_atas, r_bawah):
    """Batang hitam skala 0-100 % di kanan kurva S (seperti template/contoh pengguna): label 100 % di baris item
    pertama, 0 % di baris kosong sesudah item terakhir, batang di antaranya (tinggi disesuaikan jumlah baris)."""
    for nm in calon:
        x, y, w, h = k.bentuk(SHEET, nm)
        if h > 5 * w:  # batang tegak sempit (template: 'Rectangle ...')
            y0, y1 = k.posisi_baris(SHEET, r_atas + 1), k.posisi_baris(SHEET, r_bawah)
            k.pindah_bentuk(SHEET, nm, y=y0)
            k.atur_tinggi_bentuk(SHEET, nm, y1 - y0)
            break
    k.kosongkan(SHEET, r_atas, kol, r_bawah, kol)
    for r, teks in ((r_atas, "100%"), (r_bawah, "0%")):
        k.tulis(SHEET, r, kol, teks)
        k.gaya_teks(SHEET, r, kol, rata="tengah", ukuran=8, tebal=True, datar=True)

def _kolom_kontrak(k, b_judul, b_jumlah2, ke):
    """RE - SCHEDULE (format 'SC add'): kolom G = VOLUME KONTRAK disisipkan di kiri volume addendum dan kolom
    BOBOT KONTRAK di kiri bobot addendum. Isi KONTRAK = link ke volume / bobot item di TS awal (item baru: '-').
    Sesudahnya: G vol kontrak | H vol add | I sat | J nilai (tersembunyi) | K bobot kontrak | L bobot add | M SPK |
    minggu mulai N."""
    r1, r2 = b_judul, b_judul + 3
    r_akhir = b_jumlah2 + 5
    k.gabung_sel(SHEET, r1, 7, r2, 8, False)   # VOLUME G39:H42
    k.gabung_sel(SHEET, r1, 10, r2, 10, False)  # BOBOT J39:J42
    k.sisip_kolom(SHEET, 7, 1)                  # G baru (volume kontrak)
    k.salin_kolom(SHEET, 8, 7, 1, r1, r_akhir)
    k.sisip_kolom(SHEET, 11, 1)                 # K baru (bobot kontrak), bobot addendum -> L
    k.salin_kolom(SHEET, 12, 11, 1, r1, r_akhir)
    k.tampilkan_kolom(SHEET, 11, 11, 12)
    k.lebar_kolom(SHEET, 7, 11)
    k.lebar_kolom(SHEET, 8, 11)
    teks_add = f"ADD. {ke}".strip()
    for c1, c2, judul, (ka, kb) in ((7, 9, "VOLUME", (7, 8)), (11, 12, "BOBOT", (11, 12))):
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                k.tulis(SHEET, r, c, None)
        k.gabung_sel(SHEET, r1, c1, r1 + 1, c2)
        k.tulis(SHEET, r1, c1, judul)
        for c, t in ((ka, "KONTRAK"), (kb, teks_add)):
            k.gabung_sel(SHEET, r1 + 2, c, r2, c)
            k.tulis(SHEET, r1 + 2, c, t)
        if c2 - c1 == 2:
            k.gabung_sel(SHEET, r1 + 2, c2, r2, c2)
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                k.gaya_teks(SHEET, r, c, rata="tengah")


def _isi_kontrak(k, sh, baris, i_awal, link):
    """Isi kolom KONTRAK RE - SCHEDULE (G volume, K bobot); dipanggil SESUDAH sheet diberi nama akhir supaya
    rujukan ke sheet TS awal tidak ikut berganti nama."""
    for i, b in enumerate(baris):
        if b["jenis"] not in ("item", "subitem"):
            continue
        r, kt = i_awal + i, b.get("kontrak")
        if not kt:
            vol = bob = "-"
        elif link:
            kol = kt.get("kol") or {}
            ref = lambda c: ll.sel(kt["sheet"], c, kt["r"])  # noqa: E731
            vol = f'=IF(OR({ref(kol.get("vol", "G"))}="",{ref(kol.get("vol", "G"))}=0),"-",{ref(kol.get("vol", "G"))})'
            bob = f'=IF(OR({ref(kol.get("bobot", "J"))}="",{ref(kol.get("bobot", "J"))}=0),"-",' \
                  f'{ref(kol.get("bobot", "J"))})'
        else:
            vol, bob = kt.get("vol") or "-", kt.get("bobot") or "-"
        k.tulis(sh, r, 7, vol)
        k.tulis(sh, r, 11, bob)


def _tanda_tangan(k, r_dari, kol_akhir_cetak):
    """Blok tanda tangan TS: 4 pihak (PPK, PPTK, konsultan pengawas, kontraktor) tersebar selebar area cetak.
    Template menaruh blok kontraktor di kolom X/AB (di dalam kolom minggu) sehingga ikut terhapus bila minggu < 14;
    blok ditulis ulang di sini, format disalin dari blok PPK (kolom E), isi = link ke Database."""
    kol_e = [(ll._t(v) if v is not None else "").upper() for (v,) in k.baca_blok(SHEET, r_dari, 5, r_dari + 25, 5)]
    try:
        r0 = r_dari + next(i for i, t in enumerate(kol_e) if t.startswith("MENGETAHUI"))
    except StopIteration:
        return
    # teks rata tengah: tiap blok di kolom yang titik tengahnya paling dekat 1/8, 3/8, 5/8, 7/8 lebar area cetak
    x = [k.posisi_kolom(SHEET, c) for c in range(1, kol_akhir_cetak + 2)]
    tengah = [(x[c - 1] + x[c]) / 2 for c in range(1, kol_akhir_cetak + 1)]
    anchor = []
    for i in range(4):
        t = x[0] + (2 * i + 1) / 8 * (x[-1] - x[0])
        c = min(range(2, kol_akhir_cetak + 1), key=lambda c_: abs(tengah[c_ - 1] - t))
        anchor.append(max(c, anchor[-1] + 1) if anchor else c)
    db = ll.db_ref
    jab = [f"Database!$B${29 + i}" for i in range(3)]  # jabatan PPK (baris OPD di Database)
    isi = [
        {0: "Mengetahui/menyetujui",
         1: f'=IF({jab[0]}="","Pejabat Pembuat Komitmen",{jab[0]})',
         2: f'=IF({jab[0]}="","(PPK)",IF({jab[1]}="","",{jab[1]}))',
         3: f'=IF({jab[0]}="","",IF({jab[2]}="","",{jab[2]}))',
         8: f"={db('ppk')}", 9: ll.link(db("nipppk"))},
        {0: "Mengetahui", 1: "Pejabat Pelaksana Teknis Kegiatan", 2: "(PPTK)",
         8: f"={db('pptk')}", 9: ll.link(db("nippptk"))},
        {0: "Memeriksa/ Menyetujui", 1: "Konsultan Pengawas", 2: f"={db('konsultan')}",
         8: f"={db('dirkonsultan')}", 9: "Direktur"},
        {0: "Dibuat Oleh", 1: "Kontraktor Penyedia", 2: f"={db('kontraktor')}",
         8: f"={db('dirkontraktor')}", 9: "Direktur"},
    ]
    k.kosongkan(SHEET, r0, 2, r0 + 9, kol_akhir_cetak)  # blok template (E, K, Q, X, AB)
    for a in anchor:
        if a != 5:
            k.salin_blok(SHEET, r0, 5, r0 + 9, 5, SHEET, r0, a)  # format blok PPK (tebal / garis bawah nama)
    for a, blok in zip(anchor, isi):
        for dr in range(10):
            k.tulis(SHEET, r0 + dr, a, blok.get(dr))


def _pola_ts(P):
    """Baris pola sheet TS per jenis (TS mencerminkan MC O: baris MC O + 25)."""
    return {j: r + P["mc_off"] + 25 for j, r in P["pola"].items()}


def buat(jdw, path_out, template=ll.TEMPLATE, mesin=None, log=print, logo_opd=None, logo_konsultan=None,
         kop_kontraktor=None, simpan_db=False, link=False):
    """link=True (disimpan ke file yang sama dengan sheet sumber MC-0): no, uraian, satuan, volume, harga satuan
    = rumus link ke sheet sumber; nilai = volume x harga, bobot = nilai / total, rencana minggu = bobot x porsi.
    jdw['tpl'] = sheet template yang dipakai ('TS' / 'Real Pel'); jdw['cermin'] = sheet TS yang dicerminkan (Realisasi
    Pelaksanaan: baris & rencana = link ke TS); jdw['realisasi'] = letak realisasi kumulatif di sheet Mingguan."""
    global SHEET
    asal = SHEET
    SHEET = jdw.get("tpl") or asal
    try:
        return _buat(jdw, path_out, template, mesin, log, logo_opd, logo_konsultan, kop_kontraktor, link)
    finally:
        SHEET = asal


def _buat(jdw, path_out, template, mesin, log, logo_opd, logo_konsultan, kop_kontraktor, link):
    import kantor
    minggu = [(int(n), jd.ke_tanggal(a), jd.ke_tanggal(b)) for n, a, b in jdw["minggu"]]
    N = len(minggu)
    if N < 1:
        raise SystemExit("Jumlah minggu 0: periksa tanggal SPMK & waktu pelaksanaan.")
    baris = jd.dengan_pemisah([b for b in jdw["baris"] if b["jenis"] in ("grup", "subgrup", "induk", "item",
                                                                      "subitem")], ikut_baris=True,
                              lewati=(jdw.get("sumber") or {}).get("sembunyi") or ())
    data = dict(ll.DATA_KOSONG, **{k: v for k, v in (jdw.get("data") or {}).items() if v not in (None, "")})
    pemeliharaan = jdw.get("pemeliharaan") or 180
    tot_bobot = sum(b.get("bobot") or 0 for b in baris if b["jenis"] in ("item", "subitem"))
    if abs(tot_bobot - 100) > 0.0005:
        log(f"  * total bobot dari MC-0 = {tot_bobot:.3f} % (bukan 100 %): periksa kolom bobot (pembulatan / isian "
            "manual) di sheet MC-0")
    P = ll.pola_template(template)
    pola = _pola_ts(P)
    wv = P["_wv"][SHEET]
    # blok item template: baris sesudah pita tanggal (42) s/d sebelum JUMLAH
    b_judul = next(r for r in range(1, 80) if ll._t(wv.cell(r, 2).value).upper() == "NO" and
                   "URAIAN" in ll._t(wv.cell(r, 3).value).upper())
    b_awal = b_judul + 4          # 43: baris kosong atas (teks SPK vertikal)
    i_awal = b_awal + 1          # 44: item pertama
    b_jumlah = next(r for r in range(i_awal, wv.max_row + 1) if ll._t(wv.cell(r, 5).value).upper() == "JUMLAH")
    i_akhir = b_jumlah - 2       # 109: item terakhir (110 = baris kosong bawah)
    n_lama = i_akhir - i_awal + 1
    d = len(baris) - n_lama

    os.makedirs(os.path.dirname(os.path.abspath(path_out)) or ".", exist_ok=True)
    shutil.copy(template, path_out)
    t0 = time.time()
    k = kantor.buka(path_out, mesin)
    log(f"  mengisi template dengan {k.nama} ...")

    def tahap(nm):
        log(f"  - {nm} ({time.time() - t0:.0f} dtk)")
    try:
        # 1. data kontrak ke Database (kop & tanda tangan TS merujuknya; nanti dibekukan)
        ll.isi_database(k, P, data)
        bentuk_asli = k.nama_bentuk(SHEET)  # objek template (kotak skala %, grafik kurva S)
        # grafik kurva S: catat jarak tepi kanannya ke akhir kolom minggu, untuk disetel ulang setelah kolom berubah
        grafik = [nm for nm in bentuk_asli if nm.upper().startswith("CHART") or "GRAFIK" in nm.upper()]
        akhir_mg0 = k.posisi_kolom(SHEET, KOL_MINGGU + N_TEMPLATE)
        sisa = {nm: (lambda b_: b_[0] + b_[2] - akhir_mg0)(k.bentuk(SHEET, nm)) for nm in grafik}
        # 2. kolom minggu (sisip/hapus di DALAM blok L..AC) — SEBELUM baris pola disalin, supaya pola sudah
        #    bersusunan kolom baru
        if N < N_TEMPLATE:
            k.hapus_kolom(SHEET, KOL_MINGGU + N, N_TEMPLATE - N)
        elif N > N_TEMPLATE:
            akhir_t = KOL_MINGGU + N_TEMPLATE - 1
            k.sisip_kolom(SHEET, akhir_t, N - N_TEMPLATE)
            # hanya pita tabel (judul s/d realisasi), bukan kop/tanda tangan di bawahnya
            k.salin_kolom(SHEET, akhir_t - 1, akhir_t, N - N_TEMPLATE, b_judul + 1, b_jumlah + 5)
        kol_akhir = KOL_MINGGU + N - 1
        k.tampilkan_kolom(SHEET, KOL_MINGGU, kol_akhir, lebar_dari=KOL_MINGGU)  # template menyembunyikan mg 15-18
        kol_skala = kol_akhir + 2   # kolom di bawah batang hitam (skala 100 % .. 0 %)
        kol_cek = kol_akhir + 5     # kolom bantu di luar area cetak: jumlah per minggu & selisih thd bobot
        tahap(f"{N} kolom minggu")
        # 3. pola baris
        k.tambah_sheet("_pola")
        urut = ["grup", "subgrup", "induk", "item", "subitem"]
        for i, j in enumerate(urut):
            k.salin_baris(SHEET, pola.get(j, pola["item"]), "_pola", i + 1)
            # template punya sel minggu yang formatnya tercecer (mis. minggu ke-4 tanpa format 0,000 / garis bawah):
            # format minggu 1 dipakai untuk semua kolom minggu baris pola (isi ditimpa saat baris ditulis)
            for c in range(KOL_MINGGU + 1, kol_akhir + 1):
                k.salin_blok("_pola", i + 1, KOL_MINGGU, i + 1, KOL_MINGGU, "_pola", i + 1, c)
        # 4. ukuran blok baris
        if d > 0:
            k.sisip_baris(SHEET, i_awal + 2, d)
        elif d < 0:
            k.hapus_baris(SHEET, i_awal + 2, -d)
        i_akhir2 = i_akhir + d
        b_jumlah2 = b_jumlah + d
        tahap(f"ukuran blok diubah ({d:+d} baris)")
        # 5. baris item
        src = jdw.get("sumber") or {}
        kol = src.get("kol") or {}
        cermin = jdw.get("cermin")  # Realisasi Pelaksanaan: baris & rencana = link ke sheet TS ini
        kol_ts = jdw.get("kol_mg") or []
        if cermin:
            src = {"sheet": cermin}
            if link and not (all(b.get("r") for b in baris if b["jenis"] != "kosong") and len(kol_ts) >= N):
                link = False
                log("  * letak baris TS tidak lengkap: ditulis sebagai nilai (bukan link)")
            elif link:
                if cermin not in k.sheets():
                    k.tambah_sheet(cermin)
                log(f"  link ke sheet '{cermin}': baris pekerjaan, bobot & rencana tiap minggu")
        elif link and not (src.get("sheet") and all(x in kol for x in ("no", "uraian", "vol", "harga")) and
                           all(b.get("r") for b in baris if b["jenis"] != "kosong")):
            link = False
            log("  * sumber MC-0 tidak lengkap: baris TS ditulis sebagai nilai (bukan link)")
        if link and not cermin:
            if src["sheet"] not in k.sheets():  # mis. sheet CCO: tempat rujukan di file sementara
                k.tambah_sheet(src["sheet"])
            log(f"  link ke sheet '{src['sheet']}': no, uraian, satuan, volume, harga satuan")
        for i, b in enumerate(baris):
            r = i_awal + i
            j = b["jenis"]
            k.salin_baris("_pola", urut.index("induk" if j == "kosong" else j) + 1, SHEET, r)
            isi = [None] * 9  # B..J
            if j == "kosong":  # pemisah antar pekerjaan
                pass
            elif cermin and link:  # Realisasi Pelaksanaan: baris = link ke baris TS yang sama
                C_ = lambda c: ll.link(ll.sel(cermin, c, b["r"]))  # noqa: E731
                isi[0], isi[1] = C_("B"), C_("C")
                if j == "subitem":
                    isi[2] = C_("D")
                if j in ("item", "subitem"):
                    isi[5], isi[6], isi[7], isi[8] = C_("G"), C_("H"), C_("I"), C_("J")
            elif link and not cermin:
                S_ = lambda c: ll.sel(src["sheet"], c, b["r"])  # noqa: E731
                isi[0], isi[1] = ll.link(S_(kol["no"])), ll.link(S_(kol["uraian"]))
                if j == "subitem":  # kolom D hanya untuk subitem; selain itu kosong supaya uraian di C meluber
                    isi[2] = ll.link(S_(kol["uraian"] + 1))
                if j in ("item", "subitem"):
                    isi[5] = ll.link(S_(kol["vol"]))
                    isi[6] = ll.link(S_(kol["sat"])) if kol.get("sat") else b.get("sat") or None
                    isi[7] = ll.kali(f"G{r}", S_(kol["harga"]))                 # nilai = volume x harga satuan
                    isi[8] = (ll.link(S_(kol["bobot"])) if kol.get("bobot") else      # bobot = bobot MC-0
                              f'=IF(N(I{r})=0," ",I{r}/$I${b_jumlah2}*100)')
            else:
                if j == "subitem":
                    isi[1], isi[2] = "-", b["uraian"]
                else:
                    isi[0] = int(b["no"]) if j == "item" and str(b["no"]).isdigit() else b["no"]
                    isi[1] = b["uraian"]
                if j in ("item", "subitem"):
                    isi[5] = b.get("vol")
                    isi[6] = b.get("sat") or None
                    isi[7] = b.get("jumlah")
                    isi[8] = b.get("bobot")
            k.tulis_baris(SHEET, r, 2, isi)
            mg = [None] * N
            if cermin and j in ("item", "subitem"):  # rencana tiap minggu = link / nilai dari TS
                if link:
                    # sel minggu kosong = "" (bukan spasi: sel bergaris bawah akan menampakkan garis)
                    mg = [(lambda ref: f'=IF(N({ref})=0,"",{ref})')(ll.sel(cermin, kol_ts[w], b["r"]))
                          for w in range(N)]
                else:
                    mg = [(v or None) for v in (b.get("mg") or [])[:N]] + [None] * max(0, N - len(b.get("mg") or []))
            elif j in ("item", "subitem") and b.get("bobot") and b.get("mulai"):
                bagian = sorted(jd.sebaran(b, N).items())
                for x, (w, v) in enumerate(bagian):
                    if not link:
                        mg[w - 1] = v
                    elif x < len(bagian) - 1:  # link: rencana minggu = bobot item x porsi minggu itu (3 desimal)
                        mg[w - 1] = f"=ROUND(N($J{r})*{v / b['bobot']:.10g},3)"
                    else:  # minggu terakhir item = sisa, supaya jumlah per minggu tepat = bobot
                        H_ = ll.openpyxl.utils.get_column_letter
                        L0, L1 = H_(KOL_MINGGU + bagian[0][0] - 1), H_(KOL_MINGGU + w - 2)
                        mg[w - 1] = (f"=ROUND(N($J{r})-SUM({L0}{r}:{L1}{r}),3)" if len(bagian) > 1 else
                                     f"=ROUND(N($J{r}),3)")
            k.tulis_baris(SHEET, r, KOL_MINGGU, mg)
            # kolom bantu: cek jumlah bobot per minggu = bobot item (template: SUM tetap L..Y, sekarang ikut N)
            L_ = ll.openpyxl.utils.get_column_letter
            cek = [None] * 5
            if j in ("item", "subitem"):
                cek[0] = f"=SUM(L{r}:{L_(kol_akhir)}{r})"
                cek[4] = f"=J{r}-{L_(kol_cek)}{r}"
            k.tulis_baris(SHEET, r, kol_cek, cek)
            k.tulis(SHEET, r, kol_skala, 1 if i == 0 else None)
        k.tampilkan_baris(SHEET, b_awal, i_akhir2 + 1)
        # format baris (tebal, rata/indent, tinggi baris, sembunyi) mengikuti sumber: MC-0 (TS) / TS (Real Pel)
        import kantor
        pas = [(i_awal + i, b.get("r")) for i, b in enumerate(baris) if b["jenis"] != "kosong" and b.get("r")]
        celah = [i_awal + i for i, b in enumerate(baris) if b["jenis"] == "kosong"]
        if cermin and jdw.get("cermin_path"):
            n_f = kantor.ikut_format(k, SHEET, jdw["cermin_path"], cermin, pas,
                                     [(c, c) for c in (2, 3, 4, 7, 8, 10)], log, celah=celah)
            tahap(f"format {n_f} baris mengikuti '{cermin}'")
        elif not cermin and src.get("path") and kol.get("no") and kol.get("uraian"):
            ur = (kol["uraian"], kol["uraian"] + 1)
            ks = [(kol["no"], 2), (ur, 3), ((kol["uraian"] + 1, kol["uraian"]), 4)] + \
                 [(kol[x], c) for x, c in (("vol", 7), ("sat", 8), ("bobot", 10)) if kol.get(x)]
            n_f = kantor.ikut_format(k, SHEET, src["path"], src["sheet"], pas, ks, log, celah=celah)
            tahap(f"format {n_f} baris mengikuti '{src['sheet']}'")
        k.hapus_bentuk_kecuali(SHEET, bentuk_asli)
        # lebar grafik kurva S disetel SETELAH semua sisip/hapus baris & kolom (LibreOffice mengembalikan
        # ukuran objek bila diubah sebelum operasi baris)
        akhir_mg = k.posisi_kolom(SHEET, kol_akhir + 1)
        for nm in grafik:
            x0 = k.bentuk(SHEET, nm)[0]
            k.atur_lebar_bentuk(SHEET, nm, akhir_mg + sisa[nm] - x0)
        tahap(f"{len(baris)} baris item")
        # 6. pita minggu, teks SPK, jumlah, rencana & kumulatif
        k.tulis_baris(SHEET, b_judul + 1, KOL_MINGGU, [n for n, _, _ in minggu])
        # tanggal minggu = link ke tabel minggu Database bila sama (minggu sesudah waktu awal, mis. addendum: nilai)
        tata = ll.tata_db(k)
        ln = [ll.link_periode(tata, data, "minggu", n, a, b) for n, a, b in minggu]
        k.tulis_baris(SHEET, b_judul + 2, KOL_MINGGU, [f"={x[0]}" if x else a for x, (_, a, _) in zip(ln, minggu)])
        k.tulis_baris(SHEET, b_judul + 3, KOL_MINGGU, [f"={x[1]}" if x else b for x, (_, _, b) in zip(ln, minggu)])
        mulai, akhir = minggu[0][1], minggu[-1][2]
        tgl_spk = jd.ke_tanggal(data.get("tglspk")) or mulai
        spk = ll.db_ref("tglspk")
        k.tulis(SHEET, b_awal, KOL_MINGGU - 1, f'="SPK TANGGAL "&{ll.rumus_tgl(spk, True)}' if tgl_spk else
                f"SPK TANGGAL {tgl_id(mulai)}")
        k.tulis(SHEET, b_awal, kol_akhir + 1, f'="AKHIR SPK TANGGAL "&{ll.rumus_tgl(ln[-1][1], True)}' if ln[-1] else
                f"AKHIR SPK TANGGAL {tgl_id(akhir)}")
        k.tulis(SHEET, b_awal, kol_akhir + 3, f"MASA PEMELIHARAAN {pemeliharaan} HARI")
        L = ll.openpyxl.utils.get_column_letter
        k.tulis(SHEET, b_jumlah2, 9, f"=SUM(I{b_awal}:I{i_akhir2})")
        k.tulis(SHEET, b_jumlah2, 10, f"=SUM(J{b_awal}:J{i_akhir2})")
        k.tulis_baris(SHEET, b_jumlah2 + 1, KOL_MINGGU,
                      [f"=SUM({L(c)}{b_awal}:{L(c)}{i_akhir2})" for c in range(KOL_MINGGU, kol_akhir + 1)])
        k.tulis_baris(SHEET, b_jumlah2 + 2, KOL_MINGGU,
                      [f"={L(c)}{b_jumlah2 + 1}+{L(c - 1)}{b_jumlah2 + 2}" for c in range(KOL_MINGGU, kol_akhir + 1)])
        tahap("rencana & kumulatif")
        # 7. bekukan rujukan ke sheet lain (rujukan ke Database tetap link)
        import sampul as sp
        tetap = set(range(b_jumlah2, b_jumlah2 + 6)) | set(range(i_awal, i_akhir2 + 1))  # item, jumlah, rencana
        n_beku = sp.bekukan(k, SHEET, 1, 1, b_jumlah2 + 30, kol_akhir + 6, lewati=tetap)
        tahap(f"{n_beku} rujukan dibekukan")
        if jdw.get("realisasi"):
            _isi_realisasi(k, jdw["realisasi"], link, b_jumlah2, kol_akhir, minggu, grafik)
            tahap("realisasi per minggu, kumulatif & deviasi (dari Laporan Mingguan)")
        _skala_hitam(k, kol_skala, [nm for nm in bentuk_asli if nm not in grafik], i_awal, i_akhir2 + 1)
        tahap("batang skala 0-100 %")
        _tanda_tangan(k, b_jumlah2, kol_akhir + 4)
        tahap("tanda tangan: PPK, PPTK, konsultan pengawas, kontraktor")
        if jdw.get("kontrak_add"):  # RE - SCHEDULE: kolom VOLUME & BOBOT = KONTRAK | ADD.
            ts_awal = {b["kontrak"]["sheet"] for b in baris if b.get("kontrak")}
            _kolom_kontrak(k, b_judul, b_jumlah2, jdw["kontrak_add"])
            simpan_ts_awal = ts_awal if link else set()
            tahap("kolom KONTRAK | ADD. (volume & bobot)")
        else:
            simpan_ts_awal = set()
        # 8. hanya TS
        # 8. sampul Time Schedule (sheet COVER), lalu hanya COVER + TS
        import sampul
        nama = jdw.get("nama_sheet") or SHEET
        if jdw.get("judul"):
            k.tulis(SHEET, b_judul - 12, 2, jdw["judul"])
        sampul.bangun(k, [{"jenis": jdw.get("jenis_sampul") or "ts", "no": jdw.get("penanda") or "",
                           "judul": jdw.get("judul_sampul")}], data, logo_opd, logo_konsultan, kop_kontraktor, log)
        if nama != SHEET:
            k.ganti_nama_sheet(SHEET, nama)
        if simpan_ts_awal or jdw.get("kontrak_add"):
            for s_ in simpan_ts_awal - set(k.sheets()):  # tempat rujukan TS awal di file sementara
                k.tambah_sheet(s_)
            _isi_kontrak(k, nama, baris, i_awal, link)
        for s in k.sheets():
            simpan_juga = ({src.get("sheet"), (jdw.get("realisasi") or {}).get("sheet")} | simpan_ts_awal
                           if link else set())
            if s not in (nama, sampul.SHEET) and s not in simpan_juga and s != "Database":  # rujukan link
                k.hapus_sheet(s)
        k.simpan(path_out)
        tahap("disimpan")
    finally:
        k.tutup()
    return path_out


def _bersih(v):
    """Nilai rumus yang dibekukan; data kontrak kosong (0, '', tanggal 1899) -> sel kosong."""
    if v is None or v == "" or (isinstance(v, (int, float)) and v == 0) or \
            (isinstance(v, str) and ("1899" in v or v.strip() in ("0", "Rp. 0.00", "Rp 0"))):
        return None
    if isinstance(v, float) and v.is_integer() and abs(v) < 1e15:
        return int(v)
    if isinstance(v, str) and v.startswith("="):
        return "'" + v
    return v


def terapkan_porsi(baris, simpan, n_minggu):
    """Pasang porsi per minggu tersimpan ([{uraian, porsi}]) ke item jadwal (dicocokkan urutan & uraian)."""
    item = [x for x in baris if x["jenis"] in ("item", "subitem")]
    n = 0
    for ib, il in jd.cocokkan(item, simpan):
        porsi = {int(w): float(v) for w, v in (simpan[il].get("porsi") or {}).items()
                 if v and 1 <= int(w) <= n_minggu}
        if porsi:
            x = item[ib]
            x["porsi"] = {str(w): v for w, v in porsi.items()}
            x["mulai"], x["durasi"] = min(porsi), max(porsi) - min(porsi) + 1
            n += 1
    return n


def main():
    import argparse
    ap = argparse.ArgumentParser(description="Buat Kurva S (sheet TS) dari MC-0")
    ap.add_argument("--jadwal", default="", help="JSON jadwal dari app (baris + mulai/durasi + minggu + data)")
    ap.add_argument("--mc0", default="", help="tanpa --jadwal: file MC-0, jadwal disusun otomatis")
    ap.add_argument("--sheet", default="")
    ap.add_argument("--mulai", default="")
    ap.add_argument("--waktu", type=int, default=0)
    ap.add_argument("--pemeliharaan", type=int, default=180)
    ap.add_argument("--output", required=True)
    ap.add_argument("--gabung-ke", default="", help="tambahkan sheet TS ke workbook ini (dicadangkan dulu)")
    ap.add_argument("--mesin", default="", choices=["", "excel", "libre"])
    ap.add_argument("--nama-sheet", default="", help="mis. 'TS Add' untuk re-schedule addendum")
    ap.add_argument("--judul", default="", help="judul sheet, mis. 'RE - SCHEDULE'")
    ap.add_argument("--kop-dinas", "--logo-opd", dest="logo_opd", default="", help="gambar kop dinas (cover)")
    ap.add_argument("--kop-pengawas", "--logo-konsultan", dest="logo_konsultan", default="",
                    help="gambar kop konsultan pengawas (cover)")
    ap.add_argument("--kop-kontraktor", default="")
    ap.add_argument("--porsi", default="",
                    help="JSON [{uraian, porsi: {minggu: bobot}}] dari data proyek: jadwal item mengikuti porsi ini")
    a = ap.parse_args()
    if a.jadwal:
        with open(a.jadwal, encoding="utf-8") as f:
            jdw = json.load(f)
    elif a.mc0:
        import baca_rab as br
        data = jd.data_database(a.mc0)
        mulai = jd.ke_tanggal(a.mulai) or jd.ke_tanggal(data.get("tglspk")) or jd.ke_tanggal(data.get("tglspmk"))
        waktu = a.waktu or int(float(data.get("waktu") or 0))
        mg = jd.minggu_kalender(mulai, waktu)
        if not mg:
            raise SystemExit("Tanggal SPK & waktu pelaksanaan belum diketahui: isi --mulai & --waktu.")
        rab = br.baca(a.mc0, sheet=a.sheet or None, ikut_sembunyi=True)
        baris = jd.susun(jd.baris_dari_rab(rab), len(mg))
        kontrak_add = None
        if (a.nama_sheet or "").upper().endswith("ADD"):  # re-schedule: ikut minggu TS awal, item baru sesudah addendum
            import cco
            pn = cco.baca_penanda(a.mc0) or {}
            w_add = next((n for n, x, y in mg if pn.get("mulai") and x <= pn["mulai"] <= y), 1)
            info = jd.ikut_ts_awal(baris, a.mc0, len(mg), w_add)
            if info:
                kontrak_add = pn.get("ke") or "I"
                print(f"Re-schedule: {info['ikut']} item tetap di minggu jadwal '{info['ts']}' (bobot CCO); "
                      f"{len(info['baru'])} item baru mulai minggu {w_add}"
                      + (": " + "; ".join(info["baru"][:5]) if info["baru"] else ""))
        data = {k: (v.isoformat() if hasattr(v, "isoformat") else v) for k, v in data.items()}
        data.update(waktu=str(waktu), tglspk=mulai.isoformat())  # minggu dihitung dari tanggal SPK
        jdw = {"minggu": [[n, x.isoformat(), y.isoformat()] for n, x, y in mg], "baris": baris, "data": data,
               "pemeliharaan": a.pemeliharaan, "sumber": jd.sumber_rab(rab)}
        if kontrak_add:
            jdw["kontrak_add"] = kontrak_add
    else:
        raise SystemExit("Isi --jadwal atau --mc0.")
    if a.porsi:
        with open(a.porsi, encoding="utf-8") as f:
            n = terapkan_porsi(jdw["baris"], json.load(f), len(jdw["minggu"]))
        print(f"Jadwal dari data proyek: {n} item mengikuti porsi tersimpan")
    if a.nama_sheet:
        jdw["nama_sheet"] = a.nama_sheet
    if a.judul:
        jdw["judul"] = a.judul
    if (jdw.get("nama_sheet") or "").upper().endswith("ADD"):  # re-schedule addendum: sampul & penanda sendiri
        jdw.setdefault("judul", "RE - SCHEDULE")
        jdw.setdefault("judul_sampul", "RE - SCHEDULE")
        jdw.setdefault("penanda", "ADD")
    per, kum = jd.rencana(jdw["baris"], len(jdw["minggu"]))
    print(f"{len(jdw['minggu'])} minggu; kumulatif rencana: " + " ".join(f"{v:g}" for v in kum))
    buat(jdw, a.output, mesin=a.mesin or None, logo_opd=a.logo_opd or None, logo_konsultan=a.logo_konsultan or None,
         link=bool(a.gabung_ke),
         kop_kontraktor=a.kop_kontraktor or None, simpan_db=not a.gabung_ke)
    if a.gabung_ke:
        import kantor
        kantor.gabung_ke(a.gabung_ke, a.output, ["COVER", jdw.get("nama_sheet") or SHEET], a.mesin or None, sampul=__import__("sampul").TERAKHIR)
        os.remove(a.output)
        print(f"Selesai: {a.gabung_ke}")
    else:
        print(f"Selesai: {a.output}")


if __name__ == "__main__":
    main()
