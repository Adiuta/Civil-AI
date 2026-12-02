#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Data proyek Laporan Fisik = sumber utama; file Excel hanya OUTPUT (bisa dibangun ulang kapan saja).

Disimpan di folder proyek (<data_app>/proyek_fisik/<id>/):
    data_laporan.json        data laporan (skema di bawah)
    sumber/<file>.xlsx       salinan sumber RAB (format baris & sheet BACKUP MC-0 saat bangun ulang)
    riwayat/                 cadangan data_laporan.json tiap simpan (30 terakhir)
    riwayat_excel/           cadangan file Excel output sebelum dibangun ulang (5 terakhir)

Skema data_laporan.json (versi 1):
    versi, sumber {jenis, file, snapshot, waktu}, output (path Excel), langkah [mc0, kurva, mingguan, ...],
    kontrak {kunci DATA_KOSONG laporan_lengkap}, kop {kop_dinas, kop_kontraktor, kop_pengawas: path},
    rab {hasil baca_rab.baca tanpa path; baris item lengkap dengan status analisa},
    jadwal {minggu [[no, "YYYY-MM-DD", "YYYY-MM-DD"]], pemeliharaan},
    pekerjaan [{jenis, no, uraian, sat, vol, bobot, porsi {minggu: bobot rencana}, dalam {minggu: volume}}]
        jenis grup / subgrup / induk / item / subitem; porsi & dalam hanya untuk item / subitem.

CLI:
    python data_fisik.py impor "LAPORAN FISIK.xlsx" --proyek <folder proyek>
    python data_fisik.py bangun --proyek <folder proyek> [--output "Laporan Fisik X.xlsx"]
    python data_fisik.py excel --proyek <folder proyek>   (tulis volume Mingguan ke Excel yang ada)
    python data_fisik.py ringkas --proyek <folder proyek>
"""
import copy
import datetime as dt
import glob
import json
import os
import re
import shutil
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

VERSI = 1
NAMA_FILE = "data_laporan.json"
URUTAN = ("mc0", "kurva", "mingguan", "cco", "realpel", "bulanan", "harian", "mc100")
# langkah yang bisa dibangun ulang dari data proyek (CCO bila data['cco'] berisi isian addendum)
BISA_BANGUN = ("mc0", "kurva", "mingguan", "cco", "realpel", "bulanan", "harian", "mc100")
KOP = (("kop_dinas", "--kop-dinas"), ("kop_kontraktor", "--kop-kontraktor"), ("kop_pengawas", "--kop-pengawas"))
SIMPAN_RIWAYAT = 30
SIMPAN_EXCEL = 5


# ----------------------------------------------------------------- util
def aman_json(v):
    """Nilai -> bentuk JSON (tanggal -> ISO, tuple -> list, kunci dict -> str)."""
    if isinstance(v, (dt.datetime, dt.date)):
        return v.isoformat()
    if isinstance(v, dict):
        return {str(k): aman_json(x) for k, x in v.items()}
    if isinstance(v, (list, tuple)):
        return [aman_json(x) for x in v]
    if isinstance(v, float) and v != v:  # NaN
        return None
    return v


def _tgl(s):
    if isinstance(s, dt.datetime):
        return s.date()
    if isinstance(s, dt.date):
        return s
    try:
        return dt.date.fromisoformat(str(s)[:10])
    except (TypeError, ValueError):
        return None


def _angka(v):
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def path_data(folder):
    return os.path.join(folder, NAMA_FILE)


def ada(folder):
    return os.path.isfile(path_data(folder))


def muat(folder):
    with open(path_data(folder), encoding="utf-8") as f:
        return json.load(f)


def simpan(folder, data, jeda_cadangan=0):
    """Tulis data (atomik); versi sebelumnya dicadangkan ke riwayat/ (SIMPAN_RIWAYAT terakhir).
    jeda_cadangan = menit: cadangan baru hanya bila cadangan terakhir lebih lama dari ini (simpan otomatis editor)."""
    os.makedirs(folder, exist_ok=True)
    p = path_data(folder)
    rw = os.path.join(folder, "riwayat")
    ada_cad = sorted(glob.glob(os.path.join(rw, "data_laporan-*.json")))
    baru_saja = bool(jeda_cadangan and ada_cad and
                     (dt.datetime.now().timestamp() - os.path.getmtime(ada_cad[-1])) < jeda_cadangan * 60)
    if os.path.isfile(p) and not baru_saja:
        os.makedirs(rw, exist_ok=True)
        shutil.copy2(p, os.path.join(rw, f"data_laporan-{dt.datetime.now():%Y%m%d-%H%M%S}.json"))
        for lama in sorted(glob.glob(os.path.join(rw, "data_laporan-*.json")))[:-SIMPAN_RIWAYAT]:
            try:
                os.remove(lama)
            except OSError:
                pass
    data = dict(data, versi=VERSI, diubah=dt.datetime.now().strftime("%Y-%m-%d %H:%M"))
    tmp = p + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(aman_json(data), f, ensure_ascii=False, indent=1)
    os.replace(tmp, p)
    return data


def langkah_dari_sheet(names):
    """Tahap laporan fisik yang ada di workbook (dari nama sheet)."""
    up = [n.strip().upper() for n in names]
    tahap = []
    if any(u in ("MC O", "MC-0", "MC 0", "MC0", "MC.O") for u in up):
        tahap.append("mc0")
    if "TS" in up or "TIME SCHEDULE" in up:
        tahap.append("kurva")
    for k, cek in (("mingguan", lambda u: u.startswith("MINGGUAN")),
                   ("cco", lambda u: u == "CCO"),
                   ("realpel", lambda u: u.startswith("REAL")),
                   ("bulanan", lambda u: u.startswith("BULANAN")),
                   ("harian", lambda u: u.startswith("HARIAN")),
                   ("mc100", lambda u: u in ("MC 100", "MC-100", "MC100"))):
        if any(cek(u) for u in up):
            tahap.append(k)
    return [k for k in URUTAN if k in tahap]


# ----------------------------------------------------------------- impor dari Excel laporan fisik
def _sheet_rab(names):
    for n in names:
        if n.strip().upper() == "RAB":
            return n
    return next((n for n in names if n.strip().upper().startswith("RAB")), None)


def _pekerjaan(ts, mg):
    """Daftar pekerjaan dari TS (struktur, bobot, porsi rencana) + volume 'dalam minggu ini' dari Mingguan."""
    import jadwal as jd
    nomor_ts = [n for n, _, _ in ts["minggu"]]
    hasil = []
    for b in ts["baris"]:
        x = {"jenis": b["jenis"], "no": str(b.get("no") or ""), "uraian": b.get("uraian") or ""}
        if b["jenis"] in ("item", "subitem"):
            x.update(sat=b.get("sat") or "", vol=_angka(b.get("vol")), bobot=_angka(b.get("bobot")) or 0.0,
                     porsi={str(w): round(v, 6) for w, v in zip(nomor_ts, b.get("mg") or []) if v},
                     dalam={})
        hasil.append(x)
    if mg:
        nomor_mg = [m[0] for m in mg["minggu"]]
        item = [x for x in hasil if x["jenis"] in ("item", "subitem")]
        item_mg = [b for b in mg["baris"] if b["jenis"] in ("item", "subitem")]
        for ia, ib in jd.cocokkan(item, item_mg):
            item[ia]["dalam"] = {str(w): v for w, v in zip(nomor_mg, item_mg[ib].get("dalam") or [])
                                 if isinstance(v, (int, float)) and v}
    return hasil


def impor_excel(path, folder, data_lama=None, log=print):
    """Baca file Excel laporan fisik -> data proyek (tidak disimpan). Salinan file disimpan di folder/sumber/
    sebagai sumber format RAB & BACKUP MC-0 untuk bangun ulang."""
    import openpyxl
    import baca_rab as br
    import jadwal as jd
    import laporan_lengkap as ll
    path = os.path.abspath(path)
    wb = openpyxl.load_workbook(path, read_only=True)
    names = list(wb.sheetnames)
    wb.close()
    langkah = langkah_dari_sheet(names)
    sh_rab = _sheet_rab(names)
    if not sh_rab:
        raise SystemExit(f"Sheet RAB tidak ditemukan di {os.path.basename(path)}.")
    # salinan sumber (dipakai bangun ulang walau file asli terhapus)
    d_sumber = os.path.join(folder, "sumber")
    os.makedirs(d_sumber, exist_ok=True)
    snap = os.path.join(d_sumber, os.path.basename(path))
    if os.path.abspath(snap) != path:
        shutil.copy2(path, snap)
    log(f"Membaca RAB (sheet '{sh_rab}') ...")
    rab = br.baca(snap, sheet=sh_rab, ikut_sembunyi=True)
    rab = {k: v for k, v in rab.items() if k not in ("path", "asli")}
    if "mc0" in langkah:  # volume MC.O (ukur ulang) yang berbeda dari kontrak
        try:
            import mc100
            mc = mc100.baca_mc0(path)
            it_r = [b for b in rab["baris"] if b["jenis"] in ("item", "subitem")]
            it_m = [b for b in mc["baris"] if b["jenis"] in ("item", "subitem")]
            if len(it_r) == len(it_m):
                for b, m in zip(it_r, it_m):
                    if m.get("vol0") is not None and b.get("vol") is not None and abs(m["vol0"] - b["vol"]) > 1e-9:
                        b["vol_mc0"] = m["vol0"]
        except Exception as e:  # noqa: BLE001
            log(f"  ! volume MC.O tidak terbaca: {e}")
    log("Membaca data kontrak (Database) ...")
    kontrak = {}
    try:
        kontrak.update({k: v for k, v in ll.baca_data_kontrak(path).items() if v not in (None, "")})
    except Exception:  # noqa: BLE001
        pass
    kontrak.update({k: v for k, v in jd.data_database(path).items() if v not in (None, "")})
    ts = mg = None
    jadwal = {"minggu": [], "pemeliharaan": 180}
    if "kurva" in langkah:
        log("Membaca jadwal (TS) ...")
        ts = jd.baca_ts(path)
        jadwal["minggu"] = [[n, a, b] for n, a, b in ts["minggu"]]
    if "mingguan" in langkah:
        log("Membaca Laporan Mingguan ...")
        try:
            mg = jd.baca_mingguan(path)
        except SystemExit as e:
            log(f"  ! Mingguan tidak terbaca: {e}")
    pekerjaan = _pekerjaan(ts, mg) if ts else []
    cco_data = None
    if "cco" in langkah:
        log("Membaca CCO / addendum ...")
        try:
            cco_data = baca_cco_excel(path)
        except Exception as e:  # noqa: BLE001
            log(f"  ! CCO tidak terbaca: {e}")
    lama = data_lama or {}
    data = {
        "versi": VERSI,
        "sumber": {"jenis": "excel", "file": path, "snapshot": os.path.relpath(snap, folder),
                   "sheet_rab": sh_rab, "waktu": dt.datetime.now().strftime("%Y-%m-%d %H:%M")},
        "output": lama.get("output") or path,
        "langkah": langkah,
        "kontrak": kontrak,
        "kop": lama.get("kop") or {},
        "rab": rab,
        "jadwal": dict(jadwal, pemeliharaan=(lama.get("jadwal") or {}).get("pemeliharaan", 180)),
        "pekerjaan": pekerjaan,
        "harian": lama.get("harian") or {"minggu": "semua", "libur": "", "ahsp": ""},
    }
    if cco_data:
        data["cco"] = cco_data
    n_item = sum(1 for x in pekerjaan if x["jenis"] in ("item", "subitem"))
    n_isi = sum(len(x.get("dalam") or {}) for x in pekerjaan)
    log(f"Impor selesai: {len(rab['baris'])} baris RAB, {len(jadwal['minggu'])} minggu, {n_item} item jadwal, "
        f"{n_isi} isian volume mingguan; tahap: {', '.join(langkah) or '-'}")
    return aman_json(data)


# ----------------------------------------------------------------- hitungan (untuk pratinjau & editor)
def item_pekerjaan(data):
    return [x for x in data.get("pekerjaan") or [] if x["jenis"] in ("item", "subitem")]


def nomor_minggu(data):
    return [int(m[0]) for m in (data.get("jadwal") or {}).get("minggu") or []]


def rencana(data):
    """(per minggu, kumulatif) rencana % dari porsi item."""
    nomor = nomor_minggu(data)
    per = [round(sum(float((x.get("porsi") or {}).get(str(w)) or 0) for x in item_pekerjaan(data)), 3)
           for w in nomor]
    kum, s = [], 0.0
    for v in per:
        s += v
        kum.append(round(s, 3))
    return per, kum


def minggu(data, w):
    """Tabel Laporan Mingguan minggu ke-w seperti sheet Mingguan:
    {'baris': [{..., sd_lalu, ini, sd_ini, persen, thd_bobot}], 'rencana', 'realisasi', 'deviasi'}."""
    w = int(w)
    baris = []
    real = 0.0
    for x in data.get("pekerjaan") or []:
        b = dict(x)
        if x["jenis"] in ("item", "subitem"):
            dl = {int(k): float(v) for k, v in (x.get("dalam") or {}).items() if v not in (None, "")}
            lalu = round(sum(v for k, v in dl.items() if k < w), 6)
            ini = dl.get(w)
            sd = round(lalu + (ini or 0), 6)
            vol = x.get("vol") or 0
            pct = sd / vol * 100 if vol else 0.0
            thd = pct * (x.get("bobot") or 0) / 100
            real += thd  # dijumlah tanpa pembulatan per baris (sama dengan sheet Mingguan)
            b.update(sd_lalu=lalu, ini=ini, sd_ini=sd, persen=round(pct, 3), thd_bobot=round(thd, 3),
                     lebih=bool(vol) and sd > vol + 1e-9)
        baris.append(b)
    nomor = nomor_minggu(data)
    _, kum = rencana(data)
    ren = kum[nomor.index(w)] if w in nomor else (kum[-1] if kum else 0.0)
    real = round(real, 3)
    return {"baris": baris, "rencana": ren, "realisasi": real, "deviasi": round(real - ren, 3)}


def realisasi_kumulatif(data):
    """Realisasi kumulatif % tiap minggu (sampai minggu terakhir yang ada isian)."""
    nomor = nomor_minggu(data)
    ada_isi = [int(k) for x in item_pekerjaan(data) for k, v in (x.get("dalam") or {}).items() if v]
    akhir = max(ada_isi) if ada_isi else 0
    return [minggu(data, w)["realisasi"] for w in nomor if w <= akhir]


def _kini():
    return dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def tandai_edit(data, struktur=False):
    """Catat ada perubahan di aplikasi yang belum ditulis ke Excel. struktur=True: RAB / jadwal / data kontrak
    berubah -> Excel harus dibangun ulang (Simpan ke Excel cepat hanya menulis volume Mingguan)."""
    st = data.setdefault("status", {})
    st["edit"] = _kini()
    if struktur:
        st["struktur"] = st["edit"]


def perlu_simpan_excel(data):
    st = data.get("status") or {}
    return bool(st.get("edit")) and st.get("edit", "") > st.get("excel", "")


def perlu_bangun(data):
    """RAB / jadwal / kontrak diubah sesudah Excel terakhir dibuat -> perlu Bangun Ulang (bukan simpan cepat)."""
    st = data.get("status") or {}
    return bool(st.get("struktur")) and st.get("struktur", "") > st.get("excel", "")


# ----------------------------------------------------------------- data kontrak
KONTRAK = (
    ("Data Kontrak", (("kegiatan", "Kegiatan"), ("subkegiatan", "Sub kegiatan"), ("pekerjaan", "Pekerjaan"),
                      ("lokasi", "Lokasi"), ("nospk", "No. SPK"), ("tglspk", "Tanggal SPK"),
                      ("nilaispk", "Nilai SPK (Rp)"), ("nospmk", "No. SPMK"), ("tglspmk", "Tanggal SPMK"),
                      ("waktu", "Waktu pelaksanaan (hari)"), ("tahun", "Tahun anggaran"), ("pagu", "Pagu (Rp)"))),
    ("Penyedia & Pengawas", (("kontraktor", "Kontraktor"), ("dirkontraktor", "Direktur kontraktor"),
                             ("pelaksana", "Pelaksana"), ("k3", "Petugas K3"),
                             ("konsultan", "Konsultan pengawas"), ("dirkonsultan", "Direktur konsultan"),
                             ("teamleader", "Team leader"), ("inspector", "Inspector"))),
    ("Satker & Pejabat", (("satker", "Satker (Satuan Kerja / Dinas)"), ("ppk", "PPK"), ("nipppk", "NIP PPK"),
                          ("pptk", "PPTK"), ("nippptk", "NIP PPTK"), ("opd1", "Jabatan OPD baris 1"),
                          ("opd2", "Jabatan OPD baris 2"), ("opd3", "Jabatan OPD baris 3"))),
)
KUNCI_WAKTU = ("tglspk", "tglspmk", "waktu")


def teks_kontrak(key, v):
    """Isi kontrak -> teks form (tanggal dd/mm/yyyy, angka tanpa .0)."""
    if v in (None, ""):
        return ""
    if key in ("tglspk", "tglspmk"):
        t = _tgl(v)
        if t:
            return f"{t.day:02d}/{t.month:02d}/{t.year}"
    if key in ("nilaispk", "pagu"):
        import laporan_lengkap as ll
        n = ll._rupiah(v)
        if n is not None:
            return f"{n:,.2f}".replace(",", "_").replace(".", ",").replace("_", ".")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def minggu_dari_kontrak(kontrak):
    """[[no, 'YYYY-MM-DD', 'YYYY-MM-DD']] minggu kalender dari tanggal SPK (cadangan SPMK) & waktu pelaksanaan."""
    import jadwal as jd
    mulai = jd.ke_tanggal(kontrak.get("tglspk")) or jd.ke_tanggal(kontrak.get("tglspmk"))
    try:
        waktu = int(float(str(kontrak.get("waktu") or 0).split()[0]))
    except (ValueError, IndexError):
        waktu = 0
    return [[n, a.isoformat(), b.isoformat()] for n, a, b in jd.minggu_kalender(mulai, waktu)] if mulai else []


def set_kontrak(data, key, teks):
    """Ubah satu isian kontrak. Tanggal 'dd/mm/yyyy' disimpan ISO. -> True bila minggu jadwal ikut berubah."""
    import jadwal as jd
    k = data.setdefault("kontrak", {})
    teks = " ".join(str(teks or "").split())
    if key in ("tglspk", "tglspmk") and teks:
        t = jd.ke_tanggal(teks)
        if not t:
            raise ValueError(f"Tanggal '{teks}' tidak terbaca (pakai dd/mm/yyyy).")
        nilai = t.isoformat()
    elif key in ("nilaispk", "pagu", "waktu") and teks:
        import laporan_lengkap as ll
        nilai = ll._rupiah(teks) if key != "waktu" else teks
        if nilai is None:
            raise ValueError(f"'{teks}' bukan angka.")
    else:
        nilai = teks
    if teks_kontrak(key, k.get(key)) == teks_kontrak(key, nilai):
        return False
    if nilai in (None, ""):
        k.pop(key, None)
    else:
        k[key] = nilai
    tandai_edit(data, struktur=True)
    if key in KUNCI_WAKTU:
        baru = minggu_dari_kontrak(k)
        if baru and baru != (data.get("jadwal") or {}).get("minggu"):
            data.setdefault("jadwal", {})["minggu"] = baru
            return True
    return False


# ----------------------------------------------------------------- RAB & jadwal dari data proyek
def baris_mc0(data):
    """Baris RAB dengan volume MC-0 (vol_mc0 bila diukur ulang, selain itu volume kontrak) & jumlah MC-0."""
    hasil = []
    for b in data["rab"]["baris"]:
        b = dict(b)
        if b["jenis"] in ("item", "subitem") and b.get("vol_mc0") is not None:
            b["vol"] = b["vol_mc0"]
            b["jumlah"] = (b["vol"] or 0) * (b.get("harga") or 0)
        hasil.append(b)
    return hasil


def baris_jadwal(data):
    """Baris time schedule (jadwal.baris_dari_rab) dari MC-0 tersimpan (TS mengambil volume & bobot MC-0)."""
    import jadwal as jd
    rab = dict(data["rab"], path="", baris=baris_mc0(data))
    return jd.baris_dari_rab(rab)


def set_vol_mc0(data, i_baris, nilai):
    """Volume MC.O (hasil ukur ulang MC-0) baris RAB ke-i; None / sama dengan kontrak = ikut kontrak."""
    b = data["rab"]["baris"][i_baris]
    if b["jenis"] not in ("item", "subitem"):
        raise ValueError("Baris ini bukan item pekerjaan.")
    if nilai is None or (b.get("vol") is not None and abs(float(nilai) - float(b["vol"])) < 1e-9):
        b.pop("vol_mc0", None)
    else:
        b["vol_mc0"] = float(nilai)
    if data.get("pekerjaan") is not None:
        data["pekerjaan"] = pekerjaan_dari_rab(data, susun=False)
    tandai_edit(data, struktur=True)


def _total(rc, ppn):
    tot = rc * (1 + ppn)
    return {"rc": rc, "ppn": rc * ppn, "total": tot, "bulat": int(tot // 100 * 100)}  # ROUNDDOWN(-2) seperti sheet


def tabel_mc0(data):
    """Tabel MC-0 seperti sheet MC O: kontrak | MC.O | tambah | kurang | bobot (+ total)."""
    ppn = float(data["rab"].get("ppn") or 0.11)
    bobot = iter([x.get("bobot") for x in item_pekerjaan(data)])
    baris, rk, rm, tb, kr = [], 0.0, 0.0, 0.0, 0.0
    for i, b in enumerate(data["rab"]["baris"]):
        x = {"i": i, "jenis": b["jenis"], "no": b.get("no") or "", "uraian": b.get("uraian") or "",
             "sat": b.get("sat") or ""}
        if b["jenis"] in ("item", "subitem"):
            vk, h = b.get("vol") or 0.0, b.get("harga") or 0.0
            vm = b.get("vol_mc0") if b.get("vol_mc0") is not None else vk
            x.update(vol=vk, harga=h, jumlah=vk * h, vol_mc0=vm, ukur=b.get("vol_mc0") is not None,
                     jumlah_mc0=vm * h, tambah=max(vm - vk, 0), kurang=max(vk - vm, 0), bobot=next(bobot, None))
            x.update(j_tambah=x["tambah"] * h, j_kurang=x["kurang"] * h)
            rk += x["jumlah"]
            rm += x["jumlah_mc0"]
            tb += x["j_tambah"]
            kr += x["j_kurang"]
        baris.append(x)
    return {"baris": baris, "kontrak": _total(rk, ppn), "mc0": _total(rm, ppn), "tambah": tb, "kurang": kr,
            "ppn_persen": ppn * 100}


# ----------------------------------------------------------------- laporan bulanan & MC-100 (turunan Mingguan)
MINGGU_PER_BULAN = 4


def daftar_bulan(data):
    """[(no bulan, [no minggu])]: bulan I = minggu 1-4, II = 5-8, ... (sama dengan sheet Bulanan)."""
    hasil = {}
    for w in nomor_minggu(data):
        hasil.setdefault((w - 1) // MINGGU_PER_BULAN + 1, []).append(w)
    return sorted(hasil.items())


def label_bulan(data, b):
    mg = dict(daftar_bulan(data)).get(int(b)) or []
    if not mg:
        return f"Bulan {romawi(b)}"
    a = label_minggu(data, mg[0]).split("  ·  ")[-1].split(" – ")[0]
    z = label_minggu(data, mg[-1]).split("  ·  ")[-1].split(" – ")[-1]
    return f"Bulan {romawi(b)}  ·  minggu {romawi(mg[0])}–{romawi(mg[-1])}  ·  {a} – {z}"


def bulan(data, b):
    """Tabel Laporan Bulanan bulan ke-b: s/d bulan lalu, dalam bulan ini, s/d bulan ini, %, % thd bobot;
    rencana = rencana kumulatif minggu terakhir bulan itu."""
    mg = dict(daftar_bulan(data)).get(int(b)) or []
    if not mg:
        return {"baris": [], "rencana": 0.0, "realisasi": 0.0, "deviasi": 0.0, "minggu": []}
    w0, w1 = mg[0], mg[-1]
    baris, real = [], 0.0
    for x in data.get("pekerjaan") or []:
        y = dict(x)
        if x["jenis"] in ("item", "subitem"):
            dl = {int(k): float(v) for k, v in (x.get("dalam") or {}).items() if v not in (None, "")}
            lalu = sum(v for k, v in dl.items() if k < w0)
            ini = sum(v for k, v in dl.items() if w0 <= k <= w1)
            sd = lalu + ini
            vol = x.get("vol") or 0
            pct = sd / vol * 100 if vol else 0.0
            thd = pct * (x.get("bobot") or 0) / 100
            real += thd
            y.update(sd_lalu=round(lalu, 6), ini=round(ini, 6) or None, sd_ini=round(sd, 6),
                     persen=round(pct, 3), thd_bobot=round(thd, 3), lebih=bool(vol) and sd > vol + 1e-9)
        baris.append(y)
    nomor = nomor_minggu(data)
    _, kum = rencana(data)
    ren = kum[nomor.index(w1)] if w1 in nomor else 0.0
    real = round(real, 3)
    return {"baris": baris, "rencana": ren, "realisasi": real, "deviasi": round(real - ren, 3), "minggu": mg}


def tabel_mc100(data):
    """Tabel MC-100: kontrak | MC.O | MC.100 (volume = realisasi s/d minggu terakhir, harga = harga MC.O) + total."""
    ppn = float(data["rab"].get("ppn") or 0.11)
    item_p = item_pekerjaan(data)
    pas = dict(_pasangan([b for b in data["rab"]["baris"] if b["jenis"] in ("item", "subitem")], item_p))
    baris, tot = [], {"k": 0.0, "m": 0.0, "s": 0.0}
    ii = 0
    akhir = 0
    for x in item_p:
        for k, v in (x.get("dalam") or {}).items():
            if v:
                akhir = max(akhir, int(k))
    for i, b in enumerate(data["rab"]["baris"]):
        y = {"i": i, "jenis": b["jenis"], "no": b.get("no") or "", "uraian": b.get("uraian") or "",
             "sat": b.get("sat") or ""}
        if b["jenis"] in ("item", "subitem"):
            vk, h = b.get("vol") or 0.0, b.get("harga") or 0.0
            vm = b.get("vol_mc0") if b.get("vol_mc0") is not None else vk
            p = item_p[pas[ii]] if ii in pas else None
            v100 = sum(float(v) for v in (p.get("dalam") or {}).values() if v) if p else 0.0
            y.update(vol=vk, harga=h, jumlah=vk * h, vol_mc0=vm, jumlah_mc0=vm * h, vol100=round(v100, 6),
                     jumlah100=v100 * h, selisih=round(v100 - vm, 6))
            tot["k"] += y["jumlah"]
            tot["m"] += y["jumlah_mc0"]
            tot["s"] += y["jumlah100"]
            ii += 1
        baris.append(y)
    return {"baris": baris, "kontrak": _total(tot["k"], ppn), "mc0": _total(tot["m"], ppn),
            "mc100": _total(tot["s"], ppn), "minggu_akhir": akhir, "ppn_persen": ppn * 100}


def _pasangan(a, b):
    """Pasangan indeks item a<->b: urutan sama bila jumlahnya sama, selain itu dicocokkan uraian."""
    import jadwal as jd
    if len(a) == len(b):
        return list(zip(range(len(a)), range(len(b))))
    return jd.cocokkan(a, b)


def pekerjaan_dari_rab(data, susun=True, lama=None):
    """Daftar pekerjaan (struktur, bobot, porsi rencana) dari RAB tersimpan. susun=True: jadwal disusun otomatis
    (pola kurva S bawaan); False: porsi lama dipertahankan & diskalakan ke bobot baru. Volume mingguan lama
    ('dalam') ikut dipindah ke item yang sama."""
    import jadwal as jd
    nomor = [int(m[0]) for m in (data.get("jadwal") or {}).get("minggu") or []]
    N = len(nomor)
    baris = baris_jadwal(data)
    lama = lama if lama is not None else (data.get("pekerjaan") or [])
    item_lama = [x for x in lama if x["jenis"] in ("item", "subitem")]
    item_baru = [x for x in baris if x["jenis"] in ("item", "subitem")]
    pas = dict(_pasangan(item_baru, item_lama))
    if susun and N:
        jenis = " ".join(str((data.get("kontrak") or {}).get(k) or "") for k in ("pekerjaan", "kegiatan"))
        jd.susun(baris, N, jenis)
    hasil = []
    ib = 0
    for x in baris:
        y = {"jenis": x["jenis"], "no": str(x.get("no") or ""), "uraian": x.get("uraian") or ""}
        if x["jenis"] in ("item", "subitem"):
            bobot = float(x.get("bobot") or 0)
            y.update(sat=x.get("sat") or "", vol=_angka(x.get("vol")), bobot=bobot, porsi={}, dalam={})
            lm = item_lama[pas[ib]] if ib in pas else None
            if susun and N and bobot and x.get("mulai"):
                y["porsi"] = {str(nomor[w - 1]): v for w, v in jd.sebaran(x, N).items() if v and w <= N}
            elif lm and lm.get("porsi") and bobot:
                tot = sum(float(v) for v in lm["porsi"].values()) or 1
                y["porsi"] = {w: round(float(v) / tot * bobot, 6) for w, v in lm["porsi"].items()}
            if lm:
                y["dalam"] = dict(lm.get("dalam") or {})
            ib += 1
        hasil.append(y)
    return hasil


def susun_ulang_jadwal(data):
    data["pekerjaan"] = pekerjaan_dari_rab(data, susun=True)
    tandai_edit(data, struktur=True)


def set_porsi(data, i_pekerjaan, w, nilai):
    x = data["pekerjaan"][i_pekerjaan]
    if x["jenis"] not in ("item", "subitem"):
        raise ValueError("Baris ini bukan item pekerjaan.")
    p = x.setdefault("porsi", {})
    if nilai in (None, "", 0):
        p.pop(str(int(w)), None)
    else:
        p[str(int(w))] = float(nilai)
    tandai_edit(data, struktur=True)


def selisih_porsi(x):
    """Jumlah porsi - bobot item (0 = pas)."""
    return round(sum(float(v) for v in (x.get("porsi") or {}).values()) - float(x.get("bobot") or 0), 6)


def ubah_rab(data, i_baris, nilai):
    """Ubah baris RAB ke-i: nilai = {no, uraian, sat, vol, harga}; jumlah & bobot dihitung ulang, item jadwal ikut
    (porsi diskalakan ke bobot baru, volume mingguan tetap)."""
    b = data["rab"]["baris"][i_baris]
    for k in ("no", "uraian", "sat", "vol", "harga"):
        if k in nilai:
            b[k] = nilai[k]
    if "vol" in nilai:
        b["vol_ref"] = None  # volume diketik di app: bukan rujukan BACKUP MC-0
    if b["jenis"] in ("item", "subitem") and b.get("vol") is not None and b.get("harga") is not None:
        b["jumlah"] = b["vol"] * b["harga"]
        b.pop("jumlah_beda", None)
    if data.get("pekerjaan"):
        data["pekerjaan"] = pekerjaan_dari_rab(data, susun=False)
    tandai_edit(data, struktur=True)


def sisip_rab(data, i_sesudah, jenis="item", uraian="Item baru", sat="", vol=None, harga=None, no=""):
    """Sisipkan baris RAB sesudah baris ke-i (i = -1: paling atas). Item baru belum punya analisa (KUNING).
    -> indeks baris baru."""
    b = {"r": None, "jenis": jenis, "no": no, "uraian": uraian, "sat": sat if jenis in ("item", "subitem") else "",
         "vol": vol, "harga": harga, "status": "tanpa" if jenis in ("item", "subitem") else "", "kode": "",
         "analisa": "", "ket": "ditambahkan di aplikasi" if jenis in ("item", "subitem") else "",
         "sembunyi": False, "vol_ref": None}
    if jenis == "subitem":
        induk = next((x["uraian"] for x in reversed(data["rab"]["baris"][:i_sesudah + 1])
                      if x["jenis"] in ("induk", "item")), None)
        b["induk"] = induk
    if jenis in ("item", "subitem"):
        b["jumlah"] = (vol or 0) * (harga or 0)
    data["rab"]["baris"].insert(i_sesudah + 1, b)
    if data.get("pekerjaan") is not None:
        data["pekerjaan"] = pekerjaan_dari_rab(data, susun=False)
    tandai_edit(data, struktur=True)
    return i_sesudah + 1


def hapus_rab(data, i):
    """Hapus baris RAB ke-i (bobot item lain dihitung ulang; jadwal & volume mingguan item lain tetap)."""
    data["rab"]["baris"].pop(i)
    if data.get("pekerjaan") is not None:
        data["pekerjaan"] = pekerjaan_dari_rab(data, susun=False)
    tandai_edit(data, struktur=True)


# ----------------------------------------------------------------- CCO / addendum
def cco_baris_awal(data):
    """Baris CCO awal dari RAB (= MC-0): volume & harga CCO = MC-0."""
    hasil = []
    for b in data["rab"]["baris"]:
        if b["jenis"] not in ("grup", "subgrup", "induk", "item", "subitem"):
            continue
        x = {"jenis": b["jenis"], "no": b.get("no") or "", "uraian": b.get("uraian") or "", "sat": b.get("sat") or None,
             "baru": False}
        if b["jenis"] in ("item", "subitem"):
            x.update(vol0=b.get("vol"), harga0=b.get("harga"), vol1=b.get("vol"), harga1=b.get("harga"))
        hasil.append(x)
    return hasil


def cco_aktif(data):
    c = data.get("cco") or {}
    return c if c.get("baris") and c.get("mulai") else None


def cco_mulai(data, mulai, ke="I"):
    """Mulai CCO baru dari RAB (belum ada perubahan)."""
    import jadwal as jd
    t = jd.ke_tanggal(mulai)
    if not t:
        raise ValueError(f"Tanggal addendum '{mulai}' tidak terbaca (pakai dd/mm/yyyy).")
    data["cco"] = {"ke": ke or "I", "mulai": t.isoformat(), "baris": cco_baris_awal(data)}
    tandai_edit(data, struktur=True)


def cco_set_info(data, mulai=None, ke=None):
    import jadwal as jd
    c = data["cco"]
    if mulai is not None:
        t = jd.ke_tanggal(mulai)
        if not t:
            raise ValueError(f"Tanggal addendum '{mulai}' tidak terbaca (pakai dd/mm/yyyy).")
        c["mulai"] = t.isoformat()
    if ke is not None:
        c["ke"] = ke.strip() or "I"
    tandai_edit(data, struktur=True)


def cco_dari_addendum(data, rab_add, log=print):
    """Isi CCO dari RAB addendum (hasil baca_rab.baca): item dicocokkan ke MC-0, item baru disisipkan."""
    import cco
    rows = cco_baris_awal(data)
    cco.gabung_addendum(rows, rab_add, log=log)
    for r in rows:
        r.pop("ada", None)
    data["cco"]["baris"] = aman_json(rows)
    tandai_edit(data, struktur=True)


def cco_ubah(data, i, nilai):
    """nilai {vol1, harga1, uraian, sat, no} untuk baris CCO ke-i (uraian/sat/no hanya untuk item baru)."""
    r = data["cco"]["baris"][i]
    for k in ("vol1", "harga1"):
        if k in nilai:
            r[k] = nilai[k]
    if r.get("baru"):
        for k in ("uraian", "sat", "no"):
            if k in nilai:
                r[k] = nilai[k]
    tandai_edit(data, struktur=True)


def cco_tambah(data, i_sesudah, jenis="item"):
    rows = data["cco"]["baris"]
    r = {"jenis": jenis, "no": "", "uraian": "Item tambah", "sat": "" if jenis != "induk" else None, "baru": True}
    if jenis in ("item", "subitem"):
        r.update(vol0=None, harga0=None, vol1=0.0, harga1=0.0)
    rows.insert(i_sesudah + 1, r)
    tandai_edit(data, struktur=True)
    return i_sesudah + 1


def cco_hapus(data, i):
    if not data["cco"]["baris"][i].get("baru"):
        raise ValueError("Item MC-0 tidak bisa dihapus: isi volume CCO 0 bila pekerjaan dihilangkan.")
    data["cco"]["baris"].pop(i)
    tandai_edit(data, struktur=True)


def cco_ringkas(data):
    import cco
    return cco.ringkas((data.get("cco") or {}).get("baris") or [])


def minggu_addendum(data):
    """Nomor minggu jadwal tempat addendum mulai berlaku (None bila tidak ada CCO)."""
    c = cco_aktif(data)
    if not c:
        return None
    t = _tgl(c["mulai"])
    for n, a, b in (data.get("jadwal") or {}).get("minggu") or []:
        if t and _tgl(a) <= t <= _tgl(b):
            return int(n)
    return None


def baca_cco_excel(path):
    """Isian CCO dari sheet CCO file laporan fisik (kolom MC0 H/I, CCO K/L) + penanda mulai & addendum ke-."""
    import cco
    import mc100
    pn = cco.baca_penanda(path) or {}
    if not pn.get("sheet"):
        return None
    mc = mc100.baca_mc0(path, sheet=pn["sheet"])
    rows = []
    for b in mc["baris"]:
        if b["jenis"] == "kosong":
            continue
        x = {"jenis": b["jenis"], "no": b.get("no") or "", "uraian": b.get("uraian") or "", "sat": b.get("sat"),
             "baru": False}
        if b["jenis"] in ("item", "subitem"):
            x.update(vol0=b.get("vol"), harga0=b.get("harga"), vol1=b.get("vol0"), harga1=b.get("harga0"),
                     baru=b.get("vol") is None and b.get("harga") is None)
        rows.append(x)
    # induk baru (tanpa item MC-0 di bawahnya sebelum item baru) ikut ditandai baru
    for i, x in enumerate(rows):
        if x["jenis"] == "induk":
            anak = []
            for y in rows[i + 1:]:
                if y["jenis"] not in ("item", "subitem"):
                    break
                anak.append(y)
            if anak and all(y.get("baru") for y in anak):
                x["baru"] = True
    mulai = pn.get("mulai")
    return {"ke": pn.get("ke") or "I", "mulai": mulai.isoformat() if mulai else "", "baris": aman_json(rows)}


# ----------------------------------------------------------------- Laporan Harian
CUACA = ("Cerah", "Cerah Berawan", "Berawan", "Gerimis", "Hujan Ringan", "Hujan Lebat", "Pagi Cerah, Sore Hujan",
         "Pagi Hujan, Siang Cerah")
BAGIAN_HARIAN = ("pekerjaan", "tenaga", "bahan", "alat")


def harian_hari(data):
    return data.get("harian_hari") or {}


def harian_minggu(data):
    """{no minggu: [tanggal ISO]} dari isian harian tersimpan."""
    hasil = {}
    for t, x in sorted(harian_hari(data).items()):
        hasil.setdefault(int(x.get("minggu") or 0), []).append(t)
    return hasil


def harian_set(data, tgl, bagian, nilai):
    """Ubah satu bagian hari `tgl` (pekerjaan/bahan/alat: [[nama, jumlah, sat]], tenaga: {jenis: n}, cuaca: teks);
    hari itu ditandai 'diubah' (dipakai apa adanya saat Excel dibuat, tidak ditimpa Susun Harian)."""
    x = data.setdefault("harian_hari", {}).setdefault(tgl, {})
    x[bagian] = nilai
    x["diubah"] = True
    data.setdefault("status", {})["harian"] = _kini()
    tandai_edit(data)


def harian_kembalikan(data, tgl):
    """Hari `tgl` kembali ke hasil hitung (Susun Harian berikutnya menimpa)."""
    x = harian_hari(data).get(tgl)
    if x is not None:
        x["diubah"] = False
        data.setdefault("status", {})["harian"] = _kini()
        tandai_edit(data)


def harian_diubah(data):
    """Isian hari yang diubah di aplikasi (untuk --harian-data generate_fisik)."""
    return {t: {k: x.get(k) for k in BAGIAN_HARIAN + ("cuaca",) if x.get(k) is not None}
            for t, x in harian_hari(data).items() if x.get("diubah")}


def harian_usang(data):
    """Mingguan diubah sesudah Laporan Harian terakhir disusun -> pembagian harian perlu disusun ulang."""
    st = data.get("status") or {}
    return bool(harian_hari(data)) and st.get("edit_mingguan", "") > st.get("harian_susun", "")


def susun_harian(folder, timpa=False, log=print):
    """Hitung Laporan Harian semua minggu dari file Excel proyek (volume Mingguan disimpan ke Excel dulu bila perlu)
    lalu simpan ke data proyek. Hari yang diubah di aplikasi dipertahankan kecuali timpa=True."""
    import generate_fisik as gf
    data = muat(folder)
    path = data.get("output") or ""
    if not os.path.isfile(path):
        raise SystemExit("File Excel proyek belum ada: buat dulu dengan 'Bangun Ulang Excel'.")
    if perlu_bangun(data):
        raise SystemExit("RAB / jadwal / kontrak diubah sesudah Excel dibuat: Bangun Ulang Excel dulu.")
    if perlu_simpan_excel(data):
        log("Volume Mingguan belum di Excel: disimpan dulu ...")
        simpan_ke_excel(folder, turunan=False, log=log)
        data = muat(folder)
    h = data.get("harian") or {}
    libur = gf.baca_libur(h.get("libur") or "")
    ahsp = h.get("ahsp") or None
    log("Menyusun Laporan Harian (volume Mingguan dibagi ke hari kerja, tenaga AHSP, bahan H-1, alat) ...")
    baru = gf.rencana_harian(path, "semua", libur, ahsp if ahsp and os.path.exists(ahsp) else None)
    lama = harian_hari(data)
    simpan_hari, dipertahankan = {}, 0
    for t, x in baru.items():
        if not timpa and (lama.get(t) or {}).get("diubah"):
            simpan_hari[t] = lama[t]
            dipertahankan += 1
        else:
            simpan_hari[t] = dict(x, diubah=False)
    data["harian_hari"] = aman_json(simpan_hari)
    st = data.setdefault("status", {})
    st["harian_susun"] = st["harian"] = _kini()
    simpan(folder, data)
    log(f"Laporan Harian: {len(baru)} hari disusun" + (f", {dipertahankan} hari isian aplikasi dipertahankan"
                                                       if dipertahankan else ""))
    log(f"Selesai: {path}")
    return simpan_hari


def nilai_rab(data):
    """(real cost, ppn, total) dari RAB tersimpan."""
    rc = sum(float(b.get("jumlah") or 0) for b in data["rab"]["baris"] if b["jenis"] in ("item", "subitem"))
    ppn = float(data["rab"].get("ppn") or 0.11)
    return rc, ppn, rc * (1 + ppn)


def proyek_kosong():
    """Data proyek baru tanpa isi: data kontrak diketik di aplikasi, RAB diambil dari file di tab RAB."""
    return {
        "versi": VERSI, "sumber": {"jenis": "kosong", "file": "", "snapshot": "", "sheet_rab": ""},
        "output": "", "langkah": ["mc0", "kurva", "mingguan"], "kontrak": {}, "kop": {},
        "rab": {"sheet": "", "baris": [], "ppn": 0.11, "info": {}, "kepala": {}, "ada_sheet_analisa": False},
        "jadwal": {"minggu": [], "pemeliharaan": 180}, "pekerjaan": [],
        "harian": {"minggu": "semua", "libur": "", "ahsp": ""}, "status": {},
    }


def pasang_rab(data, rab, folder):
    """Pasang hasil scan RAB (baca_rab.baca) ke data proyek: salinan file RAB ke folder/sumber, isian kontrak yang
    masih kosong diisi dari kop RAB, jadwal item disusun otomatis bila minggu sudah ada (volume mingguan item yang
    sama dipertahankan)."""
    d_sumber = os.path.join(folder, "sumber")
    os.makedirs(d_sumber, exist_ok=True)
    snap = ""
    if rab.get("path") and os.path.isfile(rab["path"]):
        snap = os.path.join(d_sumber, os.path.basename(rab["path"]))
        if os.path.abspath(snap) != os.path.abspath(rab["path"]):
            shutil.copy2(rab["path"], snap)
    data["sumber"] = {"jenis": "rab", "file": rab.get("path") or "",
                      "snapshot": os.path.relpath(snap, folder) if snap else "", "sheet_rab": rab.get("sheet", ""),
                      "waktu": dt.datetime.now().strftime("%Y-%m-%d %H:%M")}
    k = data.setdefault("kontrak", {})
    for key, v in (rab.get("info") or {}).items():
        if v not in (None, "") and not k.get(key):
            k[key] = aman_json(v)
    data["rab"] = aman_json({kk: v for kk, v in rab.items() if kk not in ("path", "asli")})
    if not (data.get("jadwal") or {}).get("minggu"):
        data.setdefault("jadwal", {})["minggu"] = minggu_dari_kontrak(k)
    data["pekerjaan"] = pekerjaan_dari_rab(data, susun=bool(data["jadwal"]["minggu"]))
    tandai_edit(data, struktur=True)


def proyek_dari_rab(rab, kontrak, folder, output, langkah=None, pemeliharaan=180, log=print):
    """Data proyek baru dari hasil scan RAB (baca_rab.baca) + data kontrak: salinan file RAB ke folder/sumber,
    minggu dari tanggal SPK & waktu, jadwal disusun otomatis. Tidak disimpan."""
    d_sumber = os.path.join(folder, "sumber")
    os.makedirs(d_sumber, exist_ok=True)
    snap = ""
    if rab.get("path") and os.path.isfile(rab["path"]):
        snap = os.path.join(d_sumber, os.path.basename(rab["path"]))
        if os.path.abspath(snap) != os.path.abspath(rab["path"]):
            shutil.copy2(rab["path"], snap)
    kontrak = {k: v for k, v in (kontrak or {}).items() if v not in (None, "")}
    for k, v in (rab.get("info") or {}).items():
        if v not in (None, "") and not kontrak.get(k):
            kontrak[k] = v
    data = {
        "versi": VERSI,
        "sumber": {"jenis": "rab", "file": rab.get("path") or "",
                   "snapshot": os.path.relpath(snap, folder) if snap else "",
                   "sheet_rab": rab.get("sheet", ""), "waktu": dt.datetime.now().strftime("%Y-%m-%d %H:%M")},
        "output": os.path.abspath(output) if output else "",
        "langkah": [k for k in URUTAN if k in set(langkah or ("mc0", "kurva", "mingguan"))],
        "kontrak": aman_json(kontrak),
        "kop": {},
        "rab": aman_json({k: v for k, v in rab.items() if k not in ("path", "asli")}),
        "jadwal": {"minggu": minggu_dari_kontrak(kontrak), "pemeliharaan": pemeliharaan},
        "pekerjaan": [],
        "harian": {"minggu": "semua", "libur": "", "ahsp": ""},
        "status": {"edit": _kini(), "struktur": _kini()},
    }
    if not data["jadwal"]["minggu"]:
        log("  ! Tanggal SPK / waktu pelaksanaan belum diisi: jadwal disusun setelah data kontrak lengkap.")
    data["pekerjaan"] = pekerjaan_dari_rab(data, susun=bool(data["jadwal"]["minggu"]), lama=[])
    return data


BULAN3 = ("Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des")


def romawi(n):
    import jadwal as jd
    return jd.ROMAWI[int(n)] if 0 < int(n) < len(jd.ROMAWI) else str(n)


def label_minggu(data, w):
    for n, a, b in (data.get("jadwal") or {}).get("minggu") or []:
        if int(n) == int(w):
            ta, tb = _tgl(a), _tgl(b)
            if ta and tb:
                return (f"Minggu {romawi(n)}  ·  {ta.day:02d} {BULAN3[ta.month - 1]} – "
                        f"{tb.day:02d} {BULAN3[tb.month - 1]} {tb.year}")
            return f"Minggu {romawi(n)}"
    return f"Minggu {w}"


def isi_rencana(data, w, timpa=False):
    """Isi volume 'dalam minggu ini' minggu w dari rencana (volume x porsi minggu itu / bobot item), dibatasi sisa
    volume. timpa=False: isian yang sudah ada dibiarkan. -> jumlah item yang diisi."""
    n = 0
    for x in item_pekerjaan(data):
        dl = x.setdefault("dalam", {})
        if str(w) in dl and not timpa:
            continue
        p = float((x.get("porsi") or {}).get(str(w)) or 0)
        vol, bobot = x.get("vol") or 0, x.get("bobot") or 0
        if not (p and vol and bobot):
            continue
        lalu = sum(float(v) for k, v in dl.items() if int(k) < int(w))
        v = round(min(vol * p / bobot, max(vol - lalu, 0)), 3)
        if v:
            dl[str(w)] = v
            n += 1
    if n:
        tandai_edit(data)
        data["status"]["edit_mingguan"] = data["status"]["edit"]
    return n


def kosongkan_minggu(data, w):
    n = 0
    for x in item_pekerjaan(data):
        if (x.get("dalam") or {}).pop(str(w), None) is not None:
            n += 1
    if n:
        tandai_edit(data)
        data["status"]["edit_mingguan"] = data["status"]["edit"]
    return n


def set_volume(data, i_pekerjaan, w, nilai):
    """Ubah volume 'dalam minggu ini' item ke-i (indeks di data['pekerjaan']) minggu w. nilai None/0 = kosong."""
    x = data["pekerjaan"][i_pekerjaan]
    if x["jenis"] not in ("item", "subitem"):
        raise ValueError("Baris ini bukan item pekerjaan.")
    dl = x.setdefault("dalam", {})
    if nilai in (None, "", 0):
        dl.pop(str(int(w)), None)
    else:
        dl[str(int(w))] = float(nilai)
    tandai_edit(data)
    data["status"]["edit_mingguan"] = data["status"]["edit"]


# ----------------------------------------------------------------- bangun ulang Excel dari data
def _folder_kerja(folder):
    d = os.path.join(folder, "_bangun")
    os.makedirs(d, exist_ok=True)
    return d


def _tulis_json(p, isi):
    with open(p, "w", encoding="utf-8") as f:
        json.dump(aman_json(isi), f, ensure_ascii=False, indent=1)
    return p


def rencana_bangun(data, folder, output=None, langkah=None):
    """Rencana laporan_berantai dari data proyek (file JSON perantara di folder/_bangun)."""
    out = os.path.abspath(output or data.get("output") or "")
    if not out or not out.lower().endswith(".xlsx"):
        raise SystemExit("File output Excel belum ditentukan.")
    kerja = _folder_kerja(folder)
    rab = copy.deepcopy(data["rab"])
    snap = (data.get("sumber") or {}).get("snapshot")
    rab["path"] = os.path.join(folder, snap) if snap else ""
    pilih = [k for k in URUTAN if k in set(langkah or data.get("langkah") or BISA_BANGUN) and k in BISA_BANGUN]
    if "mc0" not in pilih:
        pilih.insert(0, "mc0")
    cco_ok = bool(cco_aktif(data))
    if cco_ok and langkah is None and "cco" not in pilih:
        pilih.insert(pilih.index("mc0") + 1, "cco")
    if not cco_ok:
        pilih = [k for k in pilih if k != "cco"]
    item = item_pekerjaan(data)
    if not item:
        pilih = [k for k in pilih if k == "mc0"]
    kop = []
    for key, opsi in KOP:
        p = (data.get("kop") or {}).get(key) or ""
        if p and os.path.exists(p):
            kop += [opsi, p]
    r = {
        "output": out, "langkah": pilih, "kop": kop, "sheet": rab.get("sheet", ""),
        "rab_json": _tulis_json(os.path.join(kerja, "rab.json"), rab),
        "data": _tulis_json(os.path.join(kerja, "kontrak.json"), data.get("kontrak") or {}),
        "pemeliharaan": (data.get("jadwal") or {}).get("pemeliharaan", 180),
        "minggu_mingguan": "semua", "bulan_bulanan": "semua",
        "harian": dict({"minggu": "semua", "libur": "", "ahsp": "", "pdf": False}, **(data.get("harian") or {})),
    }
    if "harian" in pilih and harian_diubah(data):
        r["harian"]["data"] = _tulis_json(os.path.join(kerja, "harian.json"), harian_diubah(data))
    if cco_ok and "cco" in pilih:
        c = data["cco"]
        r["cco"] = {"cco_data": _tulis_json(os.path.join(kerja, "cco.json"), c["baris"]),
                    "mulai": str(c.get("mulai") or "")[:10], "ke": c.get("ke") or "I"}
    if item:
        r["porsi"] = _tulis_json(os.path.join(kerja, "porsi.json"),
                                 [{"uraian": x["uraian"], "porsi": x.get("porsi") or {}} for x in item])
        r["volume"] = _tulis_json(os.path.join(kerja, "volume.json"),
                                  [{"uraian": x["uraian"], "dalam": x.get("dalam") or {}} for x in item])
    return r


def cadangkan_excel(folder, path):
    """Salin file Excel output lama ke folder/riwayat_excel sebelum dibangun ulang."""
    if not os.path.isfile(path):
        return None
    d = os.path.join(folder, "riwayat_excel")
    os.makedirs(d, exist_ok=True)
    dasar = os.path.splitext(os.path.basename(path))[0]
    tujuan = os.path.join(d, f"{dasar} {dt.datetime.now():%Y%m%d-%H%M%S}.xlsx")
    shutil.copy2(path, tujuan)
    for lama in sorted(glob.glob(os.path.join(d, "*.xlsx")), key=os.path.getmtime)[:-SIMPAN_EXCEL]:
        try:
            os.remove(lama)
        except OSError:
            pass
    return tujuan


def bangun(folder, output=None, langkah=None):
    """Bangun ulang file Excel laporan fisik dari data proyek (file lama dicadangkan dulu)."""
    import laporan_berantai as lb
    data = muat(folder)
    r = rencana_bangun(data, folder, output, langkah)
    cad = cadangkan_excel(folder, r["output"])
    if cad:
        print(f"File lama dicadangkan: {cad}")
    try:
        lb.jalankan(r)
    finally:
        shutil.rmtree(os.path.join(folder, "_bangun"), ignore_errors=True)
    data = muat(folder)
    data["output"] = r["output"]
    data.setdefault("status", {})["excel"] = _kini()
    simpan(folder, data)
    return r["output"]


def simpan_ke_excel(folder, path=None, turunan=True, log=print):
    """Tulis volume 'dalam minggu ini' dari data proyek ke sheet Mingguan file Excel yang ada (hanya sel yang
    berbeda), lalu perbarui Bulanan & MC-100 (keduanya menyalin angka Mingguan saat dibuat). Real Pel = rumus link
    ke Mingguan, ikut otomatis. Susunan item berbeda -> minta bangun ulang."""
    import jadwal as jd
    import kantor
    data = muat(folder)
    path = os.path.abspath(path or data.get("output") or "")
    if not os.path.isfile(path):
        raise SystemExit(f"File Excel tidak ada: {path}\nPakai 'Bangun Ulang Excel' untuk membuatnya dari data proyek.")
    try:
        mg = jd.baca_mingguan(path)
    except SystemExit as e:
        raise SystemExit(f"{e}\nPakai 'Bangun Ulang Excel'.")
    item_d = item_pekerjaan(data)
    item_x = [b for b in mg["baris"] if b["jenis"] in ("item", "subitem")]
    pas = jd.cocokkan(item_d, item_x)
    if len(pas) != len(item_d) or len(item_d) != len(item_x):
        raise SystemExit(f"Susunan item di Excel ({len(item_x)}) tidak sama dengan data proyek ({len(item_d)}). "
                         "Pakai 'Bangun Ulang Excel'.")
    tulis = []
    for ia, ib in pas:
        dl, bx = item_d[ia].get("dalam") or {}, item_x[ib]
        for i, (n, _, _, c) in enumerate(mg["minggu"]):
            baru = dl.get(str(n))
            baru = float(baru) if baru not in (None, "") else None
            lama = bx["dalam"][i] if i < len(bx["dalam"]) else None
            if abs((baru or 0) - (lama or 0)) > 1e-9:
                tulis.append((bx["r"], c + 1, baru))
    st = data.setdefault("status", {})
    harian_berubah = st.get("harian", "") > st.get("excel", "")
    if not tulis and not harian_berubah:
        log("Excel sudah sesuai data proyek (tidak ada sel Mingguan yang berubah).")
    elif not tulis:
        if turunan:
            _perbarui_turunan(data, folder, path, ["harian"], log)
    else:
        kantor.cek_folder_tulis(path)
        cad = cadangkan_excel(folder, path)
        log(f"Menulis {len(tulis)} sel 'dalam minggu ini' ke sheet '{mg['sheet']}' ... (cadangan: {cad})")
        k = kantor.buka(path)
        try:
            for r, c, v in tulis:
                k.tulis(mg["sheet"], r, c, v)
            k.simpan(path)
        finally:
            k.tutup()
        if turunan:
            _perbarui_turunan(data, folder, path, ["bulanan", "harian", "mc100"], log)
    st["excel"] = _kini()
    data["output"] = path
    simpan(folder, data)
    log(f"Selesai: {path}")
    return path


def _perbarui_turunan(data, folder, path, jenis, log=print):
    """Buat ulang sheet turunan Mingguan yang sudah ada di file (Bulanan, Harian, MC-100) dari data proyek."""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True)
    names = list(wb.sheetnames)
    wb.close()
    ada_lk = langkah_dari_sheet(names)
    lk = [x for x in ("bulanan", "harian", "mc100") if x in jenis and x in ada_lk]
    if not lk:
        return
    import laporan_berantai as lb
    r = rencana_bangun(data, folder, path, ["mc0"] + lk)
    r["langkah"] = lk
    try:
        lb.jalankan(r)
    finally:
        shutil.rmtree(os.path.join(folder, "_bangun"), ignore_errors=True)
    del log


def ringkas(data):
    item = item_pekerjaan(data)
    nomor = nomor_minggu(data)
    _, kum = rencana(data)
    real = realisasi_kumulatif(data)
    baris = [f"Output   : {data.get('output')}",
             f"Tahap    : {', '.join(data.get('langkah') or [])}",
             f"RAB      : {len(data['rab']['baris'])} baris; item jadwal {len(item)}; {len(nomor)} minggu",
             "Rencana  : " + " ".join(f"{v:g}" for v in kum),
             "Realisasi: " + " ".join(f"{v:g}" for v in real)]
    return "\n".join(baris)


def main():
    import argparse
    ap = argparse.ArgumentParser(description="Data proyek Laporan Fisik: impor dari Excel / bangun ulang Excel")
    ap.add_argument("aksi", choices=["impor", "bangun", "excel", "harian", "ringkas"])
    ap.add_argument("--timpa", action="store_true", help="harian: timpa juga hari yang diubah di aplikasi")
    ap.add_argument("file", nargs="?", default="", help="impor: file Excel laporan fisik")
    ap.add_argument("--proyek", required=True, help="folder proyek (tempat data_laporan.json)")
    ap.add_argument("--output", default="", help="bangun: file Excel hasil (default: output tersimpan)")
    ap.add_argument("--langkah", default="", help="bangun: kunci dipisah koma (default: tahap tersimpan)")
    a = ap.parse_args()
    if a.aksi == "impor":
        if not os.path.isfile(a.file):
            raise SystemExit(f"File tidak ada: {a.file}")
        lama = muat(a.proyek) if ada(a.proyek) else None
        data = impor_excel(a.file, a.proyek, lama)
        data["status"] = {"excel": _kini()}
        simpan(a.proyek, data)
        print(f"Tersimpan: {path_data(a.proyek)}")
    elif a.aksi == "bangun":
        if not ada(a.proyek):
            raise SystemExit("Data proyek belum ada: impor dari Excel dulu.")
        lk = [x.strip() for x in a.langkah.split(",") if x.strip()] or None
        print(f"Selesai: {bangun(a.proyek, a.output or None, lk)}")
    elif a.aksi == "harian":
        if not ada(a.proyek):
            raise SystemExit("Data proyek belum ada: impor dari Excel dulu.")
        susun_harian(a.proyek, timpa=a.timpa)
    elif a.aksi == "excel":
        if not ada(a.proyek):
            raise SystemExit("Data proyek belum ada: impor dari Excel dulu.")
        simpan_ke_excel(a.proyek, a.output or None)
    else:
        print(ringkas(muat(a.proyek)))


if __name__ == "__main__":
    main()
