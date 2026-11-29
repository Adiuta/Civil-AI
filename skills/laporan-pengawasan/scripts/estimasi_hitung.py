#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Mesin hitung menu Estimasi RAB (tanpa Excel): database AHSP (estimasi_db) + data proyek -> seluruh hasil.

Alur:  HARGA -> DETAIL AHSP (koef x harga) -> HARGA SATUAN (+ Overhead & Profit, dibulatkan) -> RAB (x volume)
       -> REKAP & DASHBOARD -> RAP (biaya pelaksanaan & margin) -> KEBUTUHAN (belanja) -> JADWAL -> PROGRES

Data proyek (dict, disimpan di proyek.json):
  "setting":  identitas, ppn, oh, bulat, nodok, dana, jenis, kota_tgl, pengesahan [6 pihak],
              rap {fupah, fbahan, falat, flain, ohp, risk, target}, jadwal {mulai, unit, periode}
              daerah (nama daftar harga daerah di database; kosong = harga dasar)
  "harga":    {kode_harga: harga}  — harga khusus proyek ini (menimpa harga daerah & harga dasar)
  "rab":      [{"uraian", "kode", "volume", "manual"}]  — baris tanpa kode & tanpa harga manual = judul kelompok
  "jadwal":   {judul kelompok: {"mulai": n, "durasi": n}}  (opsional; kosong = otomatis)
  "progres":  {judul kelompok: {"<periode>": persen 0-100}} (kumulatif; kosong = ikut periode sebelumnya)

Pembulatan meniru Excel (ROUND setengah menjauhi nol). Komponen analisa yang merujuk analisa lain (kode diawali
'→') dihitung dari rincian analisa yang dirujuk.
"""
import datetime as dt
from decimal import ROUND_HALF_UP, Decimal

from estimasi_db import peta_harga

SETTING_BAWAAN = {
    "nama": "", "lokasi": "", "pemilik": "", "pelaksana": "", "tahun": "", "ppn": 0.11, "oh": 0.10, "bulat": 100,
    "mata_uang": "Rp", "daerah": "", "nodok": "", "dana": "", "jenis": "", "kota_tgl": "",
    "pengesahan": [{"tampil": i < 3, "jabatan": j, "nama": "", "instansi": "", "nip": ""}
                   for i, j in enumerate(("Dibuat oleh,", "Diperiksa oleh,", "Disetujui oleh,", "Mengetahui,", "", ""))],
    "rap": {"fupah": 0.95, "fbahan": 0.93, "falat": 0.95, "flain": 1.0, "ohp": 0.05, "risk": 0.02, "target": 0.07},
    "jadwal": {"mulai": "", "unit": "Minggu", "periode": 12},
}
MAKS_PERIODE = 104


def rnd(x, n=0):
    """ROUND Excel (setengah menjauhi nol)."""
    try:
        return float(Decimal(repr(float(x))).quantize(Decimal(1).scaleb(-n), rounding=ROUND_HALF_UP))
    except (ValueError, ArithmeticError):
        return 0.0


def angka(v):
    """Volume / harga isian: angka atau None (kosong). Teks yang bukan angka -> 'janggal' (str)."""
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(" ", "")
    if not s:
        return None
    if s.count(",") == 1 and s.count(".") >= 1 and s.index(",") > s.rindex("."):
        s = s.replace(".", "").replace(",", ".")
    elif s.count(",") == 1 and "." not in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return str(v)


def setting_lengkap(s):
    hasil = {k: (dict(v) if isinstance(v, dict) else list(v) if isinstance(v, list) else v)
             for k, v in SETTING_BAWAAN.items()}
    for k, v in (s or {}).items():
        if isinstance(v, dict) and isinstance(hasil.get(k), dict):
            hasil[k].update(v)
        else:
            hasil[k] = v
    peng = list(hasil.get("pengesahan") or [])
    while len(peng) < 6:
        peng.append({"tampil": False, "jabatan": "", "nama": "", "instansi": "", "nip": ""})
    hasil["pengesahan"] = peng[:6]
    return hasil


def tanggal(s):
    if isinstance(s, dt.date):
        return s
    s = str(s or "").strip()
    for f in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y"):
        try:
            return dt.datetime.strptime(s[:10], f).date()
        except ValueError:
            continue
    return None


def tambah_bulan(d, n):
    m = d.month - 1 + n
    y, m = d.year + m // 12, m % 12 + 1
    import calendar
    return d.replace(year=y, month=m, day=min(d.day, calendar.monthrange(y, m)[1]))


class Estimasi:
    def __init__(self, db, proyek):
        self.db = db
        self.p = proyek
        self.s = setting_lengkap(proyek.get("setting"))
        self.H = {h["kode"]: h for h in db.get("harga", [])}
        self.A = {a["kode"]: a for a in db.get("analisa", [])}
        daerah = str(self.s.get("daerah") or "")
        self.daerah = daerah if daerah in (db.get("daerah") or {}) else ""
        self.HB = peta_harga(db, self.daerah, proyek.get("harga"))
        self._bl = {}
        self.hitung()

    # ------------------------------------------------------------ analisa
    def harga_komp(self, kode):
        """Harga komponen yang berlaku di proyek ini (khusus proyek > daerah > dasar)."""
        return self.HB.get(kode, (0.0, ""))[0]

    def sumber_harga(self, kode):
        return self.HB.get(kode, (0.0, ""))[1]

    def biaya_langsung(self, kode, _jejak=()):
        """{'Upah','Bahan','Alat','jumlah','rinci': [(kode_harga, nama, kat, sat, koef, harga, jumlah)]} per 1 satuan."""
        if kode in self._bl:
            return self._bl[kode]
        a = self.A.get(kode)
        hasil = {"Upah": 0.0, "Bahan": 0.0, "Alat": 0.0, "jumlah": 0.0, "rinci": []}
        if not a or kode in _jejak:
            return hasil
        for kh, koef, kat, nama, sat in a["komponen"]:
            if str(kh).startswith("→") and kh[1:] in self.A:  # rujukan ke analisa lain
                sub = self.biaya_langsung(kh[1:], _jejak + (kode,))
                for k in ("Upah", "Bahan", "Alat"):
                    hasil[k] += rnd(koef * sub[k], 2)
                harga = sub["jumlah"]
                jml = sum(rnd(koef * sub[k], 2) for k in ("Upah", "Bahan", "Alat"))
            else:
                harga = self.harga_komp(kh)
                jml = rnd(koef * harga, 2)
                hasil[kat if kat in hasil else "Bahan"] += jml
            hasil["rinci"].append((kh, nama, kat, sat, koef, harga, jml))
        hasil["jumlah"] = hasil["Upah"] + hasil["Bahan"] + hasil["Alat"]
        self._bl[kode] = hasil
        return hasil

    def harga_satuan(self, kode):
        bl = self.biaya_langsung(kode)["jumlah"]
        b = max(float(self.s.get("bulat") or 1), 1)
        return rnd(bl * (1 + float(self.s.get("oh") or 0)) / b, 0) * b

    def cari(self, kata1="", kata2="", batas=500):
        k1, k2 = kata1.strip().lower(), kata2.strip().lower()
        if not k1 and not k2:
            return []
        hasil = []
        for a in self.db.get("analisa", []):
            n = a["nama"].lower()
            if (not k1 or k1 in n or k1 == a["kode"].lower()) and (not k2 or k2 in n):
                hasil.append(a)
                if len(hasil) >= batas:
                    break
        return hasil

    # ------------------------------------------------------------ hitung semua
    def hitung(self):
        s, r = self.s, self.s["rap"]
        self.baris = []
        judul, no = "", 0
        for i, b in enumerate(self.p.get("rab", [])):
            uraian = str(b.get("uraian") or "").strip()
            kode = str(b.get("kode") or "").strip()
            manual = angka(b.get("manual"))
            manual = manual if isinstance(manual, float) else None
            vol = angka(b.get("volume"))
            item = bool(kode) or manual is not None
            x = {"i": i, "uraian": uraian, "kode": kode, "manual": manual, "vol_isi": b.get("volume"),
                 "item": item, "judul_baris": bool(uraian) and not item}
            if x["judul_baris"]:
                judul = uraian
            x["judul"] = judul if (item or x["judul_baris"]) else ""
            if item:
                no += 1
                x["no"] = no
                ada = kode in self.A
                sat_isi = str(b.get("satuan") or "").strip()  # satuan isian (untuk harga manual / ganti satuan)
                x["satuan"] = sat_isi or ("ls" if manual is not None else (self.A[kode]["satuan"] if ada else "?"))
                x["harga"] = manual if manual is not None else (self.harga_satuan(kode) if ada else 0.0)
                x["divisi"] = self.A[kode].get("divisi", "") if (ada and manual is None) else ""
                x["vol"] = vol if isinstance(vol, float) else None
                x["janggal"] = isinstance(vol, str) or (isinstance(vol, float) and vol < 0)
                x["jumlah"] = rnd(x["vol"] * x["harga"], 2) if x["vol"] is not None else None
                v = x["vol"] if x["vol"] is not None else 0.0
                bl = self.biaya_langsung(kode) if (manual is None and ada) else None
                x["u1"], x["b1"], x["a1"] = (bl["Upah"], bl["Bahan"], bl["Alat"]) if bl else (0.0, 0.0, 0.0)
                x["l1"] = manual if manual is not None else 0.0
                # komposisi biaya langsung (REKAP) & RAP
                x["komp"] = {k: v * bl[k] for k in ("Upah", "Bahan", "Alat")} if bl else {"Upah": 0, "Bahan": 0,
                                                                                           "Alat": 0}
                x["rab"] = rnd(v * x["harga"], 2)
                x["rap_u"] = rnd(v * x["u1"] * r["fupah"], 2)
                x["rap_b"] = rnd(v * x["b1"] * r["fbahan"], 2)
                x["rap_a"] = rnd(v * x["a1"] * r["falat"], 2)
                x["rap_l"] = rnd(v * x["l1"] * r["flain"], 2)
                x["rap"] = x["rap_u"] + x["rap_b"] + x["rap_a"] + x["rap_l"]
                x["laba"] = x["rab"] - x["rap"]
                x["margin"] = x["laba"] / x["rab"] if x["rab"] else None
                x["ohp"] = rnd(v * max(0.0, rnd(x["harga"] - (x["u1"] + x["b1"] + x["a1"]), 2)), 2) if bl else 0.0
            self.baris.append(x)
        items = [x for x in self.baris if x["item"]]
        self.items = items
        self.total = sum(x["jumlah"] or 0 for x in items)
        self.ppn = rnd(self.total * float(s.get("ppn") or 0), 0)
        self.total_ppn = self.total + self.ppn
        # REKAP: kelompok = baris judul (urut muncul); jumlah = item yang judulnya bernama sama
        self.kelompok = []
        for x in self.baris:
            if x["judul_baris"]:
                jml = sum(y["jumlah"] or 0 for y in items if y["judul"] == x["uraian"])
                self.kelompok.append({"nama": x["uraian"], "jumlah": jml,
                                      "bobot": jml / self.total if self.total else 0.0})
        self.komp = {k: sum(x["komp"][k] for x in items) for k in ("Upah", "Bahan", "Alat")}
        self.komp_total = sum(self.komp.values())
        self._rap()
        self._kebutuhan()
        self._jadwal()
        self._progres()
        self._cek()

    def _rap(self):
        r = self.s["rap"]
        it = self.items
        t = {k: sum(x[k] for x in it) for k in ("rab", "rap_u", "rap_b", "rap_a", "rap_l", "rap", "ohp")}
        t["laba_langsung"] = t["rab"] - t["rap"]
        t["overhead"] = rnd(t["rap"] * r["ohp"], 0)
        t["risiko"] = rnd(t["rap"] * r["risk"], 0)
        t["total_rap"] = t["rap"] + t["overhead"] + t["risiko"]
        t["nilai_rab"] = self.total
        t["laba"] = self.total - t["total_rap"]
        t["margin"] = t["laba"] / self.total if self.total else None
        t["efisiensi"] = (t["rab"] - t["ohp"]) - t["rap"]
        t["rekon"] = t["ohp"] + t["efisiensi"] - t["overhead"] - t["risiko"]
        if not self.total:
            t["status"], t["status_teks"] = "", "Belum ada data — isi RAB terlebih dahulu."
        elif t["laba"] < 0:
            t["status"], t["status_teks"] = "RUGI", "RUGI — rencana biaya pelaksanaan melampaui nilai RAB."
        elif t["margin"] < r["target"]:
            t["status"] = "WASPADA"
            t["status_teks"] = f"WASPADA — margin {t['margin']:.1%} di bawah target {r['target']:.1%}."
        else:
            t["status"] = "AMAN"
            t["status_teks"] = f"AMAN — margin {t['margin']:.1%} memenuhi target {r['target']:.1%}."
        self.rap = t

    def _kebutuhan(self):
        vol = {}
        for x in self.items:
            if x["manual"] is None and x["kode"] in self.A and x["vol"] is not None:
                vol[x["kode"]] = vol.get(x["kode"], 0.0) + x["vol"]
        need = {}

        def tambah(kode, v, jejak=()):
            if kode in jejak:
                return
            for kh, koef, kat, nama, sat in self.A[kode]["komponen"]:
                if str(kh).startswith("→") and kh[1:] in self.A:
                    tambah(kh[1:], v * koef, jejak + (kode,))
                else:
                    need[kh] = need.get(kh, 0.0) + rnd(v * koef, 6)
        for kode, v in vol.items():
            tambah(kode, v)
        urut = {"Upah": 0, "Bahan": 1, "Alat": 2}
        hasil = []
        for pos, h in enumerate(self.db.get("harga", [])):
            if need.get(h["kode"], 0) > 0:
                hrg = self.harga_komp(h["kode"])
                hasil.append({"kode": h["kode"], "nama": h["nama"], "kategori": h["kategori"], "satuan": h["satuan"],
                              "kebutuhan": need[h["kode"]], "harga": hrg, "jumlah": rnd(need[h["kode"]] * hrg, 2),
                              "_u": (urut.get(h["kategori"], 3), pos)})
        hasil.sort(key=lambda z: z["_u"])
        self.kebutuhan = hasil
        self.kebutuhan_total = {k: sum(z["jumlah"] for z in hasil if z["kategori"] == k) for k in urut}
        self.analisa_dipakai = [a for a in self.db.get("analisa", []) if a["kode"] in vol or any(
            x["kode"] == a["kode"] and x["manual"] is None for x in self.items)]

    def _jadwal(self):
        j = self.s["jadwal"]
        n = max(1, min(int(float(j.get("periode") or 1)), MAKS_PERIODE))
        self.n_periode = n
        atur = self.p.get("jadwal") or {}
        baris, sebelum = [], None
        for k in self.kelompok:
            o = atur.get(k["nama"]) or {}
            try:
                durasi = int(o["durasi"]) if o.get("durasi") not in (None, "") else None
            except (TypeError, ValueError):
                durasi = None
            try:
                mulai = int(o["mulai"]) if o.get("mulai") not in (None, "") else None
            except (TypeError, ValueError):
                mulai = None
            durasi = durasi if durasi and durasi > 0 else max(1, int(rnd(k["bobot"] * n, 0)))
            mulai = mulai if mulai and mulai > 0 else (1 if sebelum is None else sebelum[0] + sebelum[1])
            per = [k["bobot"] / durasi if (p <= n and mulai <= p <= mulai + durasi - 1) else 0.0
                   for p in range(1, n + 1)]
            baris.append({"nama": k["nama"], "bobot": k["bobot"], "mulai": mulai, "durasi": durasi,
                          "atur": bool(o.get("mulai") or o.get("durasi")), "periode": per})
            sebelum = (mulai, durasi)
        self.jadwal = baris
        self.rencana = [sum(b["periode"][p] for b in baris) for p in range(n)]
        kum, a = [], 0.0
        for v in self.rencana:
            a += v
            kum.append(a)
        self.rencana_kum = kum
        self.rencana_rp = [rnd(v * self.total, 0) for v in kum]
        mulai = tanggal(j.get("mulai"))
        self.label_periode = []
        for p in range(n):
            if not mulai:
                self.label_periode.append("")
            elif j.get("unit") == "Bulan":
                self.label_periode.append(tambah_bulan(mulai, p).strftime("%d/%m"))
            else:
                self.label_periode.append((mulai + dt.timedelta(days=7 * p)).strftime("%d/%m"))
        akhir = kum[-1] if kum else 0
        if not self.kelompok:
            self.jadwal_status = "Belum ada kelompok pekerjaan — buat baris judul di RAB terlebih dahulu."
        elif rnd(akhir, 4) < 1:
            self.jadwal_status = (f"PERHATIAN: Kurva baru mencapai {akhir:.1%} pada periode terakhir — perpanjang "
                                  "jumlah periode atau perpendek durasi kelompok.")
        else:
            self.jadwal_status = "LENGKAP — seluruh bobot pekerjaan terjadwal sampai 100%."

    def _progres(self):
        n = self.n_periode
        isian = self.p.get("progres") or {}
        lapor = 0
        for k in self.kelompok:
            for p, v in (isian.get(k["nama"]) or {}).items():
                try:
                    if v not in (None, "") and 1 <= int(p) <= n:
                        float(v)
                        lapor = max(lapor, int(p))
                except (TypeError, ValueError):
                    continue
        self.p_lapor = lapor
        rows = []
        for jb in self.jadwal:
            data = isian.get(jb["nama"]) or {}
            real, akhir = [], 0.0
            for p in range(1, n + 1):
                if p > lapor:
                    real.append(None)
                    continue
                v = data.get(str(p))
                try:
                    akhir = min(1.0, max(0.0, float(v) / 100.0)) if v not in (None, "") else akhir
                except (TypeError, ValueError):
                    pass
                real.append(akhir)
            renc = (min(1.0, max(0.0, (lapor - jb["mulai"] + 1) / jb["durasi"])) if lapor else 0.0)
            re_ = real[lapor - 1] if lapor else 0.0
            rows.append({"nama": jb["nama"], "bobot": jb["bobot"], "rencana": renc, "realisasi": re_,
                         "deviasi": re_ - renc, "real": real, "isian": data})
        self.progres = rows
        self.real_kum = [(sum(r["bobot"] * r["real"][p] for r in rows) if p < lapor else None) for p in range(n)]
        self.deviasi = [(self.real_kum[p] - self.rencana_kum[p]) if p < lapor else None for p in range(n)]
        self.prestasi = [(rnd(self.real_kum[p] * self.total, 0) if p < lapor else None) for p in range(n)]
        if lapor:
            self.ringkas_progres = {"rencana": self.rencana_kum[lapor - 1], "realisasi": self.real_kum[lapor - 1],
                                    "deviasi": self.deviasi[lapor - 1], "prestasi": self.prestasi[lapor - 1],
                                    "sisa": self.total - self.prestasi[lapor - 1]}
            d = self.deviasi[lapor - 1]
            self.progres_status = (f"LEBIH CEPAT — realisasi unggul {d:.1%} dari rencana." if d > 0.005 else
                                   f"TERLAMBAT — realisasi tertinggal {-d:.1%} dari rencana." if d < -0.005 else
                                   "SESUAI RENCANA — deviasi di bawah 0,5%.")
        else:
            self.ringkas_progres = {"rencana": 0.0, "realisasi": 0.0, "deviasi": 0.0, "prestasi": 0.0,
                                    "sisa": self.total}
            self.progres_status = "Belum ada laporan — isi persen penyelesaian kelompok pekerjaan."

    def _cek(self):
        nama = [x["uraian"] for x in self.baris if x["judul_baris"]]
        self.cek = {
            "judul_kembar": sum(1 for n in nama if nama.count(n) > 1),
            "volume_janggal": sum(1 for x in self.items if x["janggal"]),
            "tanpa_harga": sum(1 for z in self.kebutuhan if z["harga"] <= 0),
            "kode_tidak_ada": sum(1 for x in self.items if x["manual"] is None and x["kode"] not in self.A),
        }
        n = sum(self.cek.values())
        self.cek_status = ("BERSIH — tidak ada kejanggalan terdeteksi." if n == 0 else
                           f"PERHATIAN: Ada {n} hal yang perlu diperiksa sebelum angka dipakai.")

    # ------------------------------------------------------------ ringkasan dashboard
    def dashboard(self):
        return {
            "total": self.total, "ppn": self.ppn, "total_ppn": self.total_ppn, "n_item": len(self.items),
            "n_kelompok": len(self.kelompok), "komp": self.komp, "komp_total": self.komp_total,
            "rata_item": self.total / len(self.items) if self.items else 0.0,
            "total_rap": self.rap["total_rap"], "laba": self.rap["laba"], "margin": self.rap["margin"],
            "kebutuhan": self.kebutuhan_total, "periode": f"{self.n_periode} {self.s['jadwal'].get('unit') or 'periode'}",
            "rencana_akhir": self.rencana_kum[-1] if self.rencana_kum else 0.0,
            "progres": self.ringkas_progres, "cek": self.cek, "cek_status": self.cek_status,
        }
