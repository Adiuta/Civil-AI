#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
GUI Civil AI Workspace (CustomTkinter + komponen scripts/ui.py): sidebar Dashboard / Laporan Pengawasan /
Laporan Fisik, mode terang/gelap.

Tab 1  Data kontrak & logo : isian kontrak konsultan pengawas, logo perusahaan, logo OPD (kop),
                             tanda tangan + stempel, catatan pengawas & kendala.
Tab 2  Laporan fisik       : folder DATA FISIK (satu subfolder per paket berisi Excel laporan fisik,
                             gambar 1_denah/2_tampak/3_potongan/peta_lokasi, dokumentasi/minggu_N)
                             + tabel kelengkapan tiap paket; folder output.
Tab 3  AI & periode        : model AI lokal (Ollama) / tanpa AI, paket, minggu/bulan.
Bawah                      : tombol Laporan Lengkap, PPT Mingguan, PPT Bulanan + log proses.

Template Word/Excel selalu memakai bawaan app (folder template/ skill).
Isian tab 1 disimpan di profil pengguna (%APPDATA%/laporan-pengawasan/data) lalu diberikan
ke script lewat --data-app.

Jalankan: klik dua kali "Buka GUI.bat", atau  pythonw scripts/gui_laporan.py
"""
import datetime as dt
import io
import json
import os
import queue
import re
import shutil
import subprocess
import sys
import threading
import urllib.request

import tkinter as tk
from tkinter import filedialog, messagebox

import customtkinter as ctk

FROZEN = getattr(sys, "frozen", False)  # True saat dijalankan sebagai .exe (PyInstaller)
if FROZEN:
    HERE = SKILL_DIR = getattr(sys, "_MEIPASS", os.path.dirname(sys.executable))
else:
    HERE = os.path.dirname(os.path.abspath(__file__))
    SKILL_DIR = os.path.dirname(HERE)
sys.path.insert(0, HERE)
import buat_laporan as bl  # noqa: E402  (aturan folder & form yang sama dengan script)
import ui  # noqa: E402  (komponen CustomTkinter berpola ttk)
import ui as ttk  # noqa: E402  (kode lama memakai nama ttk.*)

try:
    from PIL import Image, ImageTk
except Exception:  # pratinjau logo saja; GUI tetap jalan tanpa Pillow
    Image = ImageTk = None

def _versi():
    try:
        with open(os.path.join(SKILL_DIR, "VERSION"), encoding="utf-8") as f:
            return f.read().strip()
    except Exception:
        return "?"


VERSI = _versi()
OLLAMA_URL = "http://localhost:11434"
TANPA_AI = "Tanpa AI (kalimat baku)"
HARI_ID = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"]
MODEL_SARAN = ["qwen3:4b-instruct", "qwen3:8b", "qwen3:4b"]
FISIK_DEFAULT = r"G:\My Drive\LAPORAN PENGAWASAN\DATA FISIK"
IS_WIN = sys.platform.startswith("win")
RE_ANSI = re.compile(r"\x1b\[[0-9;?]*[A-Za-z]")

if IS_WIN:
    APP_HOME = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "laporan-pengawasan")
else:
    APP_HOME = os.path.join(os.path.expanduser("~"), ".config", "laporan-pengawasan")
CFG_PATH = os.path.join(APP_HOME, "gui.json")
DATA_APP = os.path.join(APP_HOME, "data")

# label form (sama persis dengan FORM_LABEL di buat_laporan.py) -> kunci simpan
FIELD_KONTRAK = [
    ("Pemberi Tugas", "pemberi_tugas", "Dinas / OPD"),
    ("Pekerjaan", "pekerjaan", "nama paket jasa pengawasan"),
    ("Lokasi", "lokasi", "kosong = dari laporan fisik"),
    ("Tahun Anggaran", "tahun", "mis. 2026"),
    ("Konsultan Pengawas", "konsultan", "mis. CV. Nama Konsultan"),
    ("No. SPK", "no_spk", "SPK konsultan"),
    ("Tanggal SPK", "tgl_spk", "format: 05 Juni 2026"),
    ("Nilai Kontrak", "nilai_spk", "mis. Rp 15.000.000"),
    ("Kota", "kota", "tempat tanda tangan; kosong = kabupaten/kota dari lokasi"),
]
LOGO = [
    ("Logo perusahaan", "logo_perusahaan", "logo konsultan: laporan mingguan & cover PPT"),
    ("Logo / kop OPD", "logo_opd", "kop dinas: laporan mingguan, cover & pembatas"),
    ("Tanda tangan", "tanda tangan direktur", "tanda tangan + stempel direktur: Kata Pengantar"),
]
GAMBAR_PAKET = [("1_denah", "Denah"), ("2_tampak", "Tampak"), ("3_potongan", "Potongan"), ("peta_lokasi", "Peta")]


# ------------------------------------------------------------------ util
def nama_hasil(jenis, folder):
    """Nama file hasil: '<jenis> <nama folder hasil>.xlsx', mis. 'MC0 SDN 2 Sangkan Gunung.xlsx'."""
    return bl.nama_hasil(jenis, folder)


def muat_cfg():
    try:
        with open(CFG_PATH, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def simpan_cfg(cfg):
    try:
        os.makedirs(APP_HOME, exist_ok=True)
        with open(CFG_PATH, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


# ------------------------------------------------------------ proyek Laporan Pengawasan
# Satu PROYEK = satu kontrak pengawasan yang dilanjutkan tiap minggu. Di folder aplikasi hanya DATA-nya:
#   <data>/proyek/<id>/proyek.json   nama, waktu, isian GUI (kontrak, path file fisik, pilihan, riwayat laporan),
#                                    'logo' {key: path} & 'gambar' {file fisik: {ilustrasi: {key: path},
#                                    foto: {minggu: {slot: path}}}} -> hanya PATH file asli (tidak disalin)
#                    /DATA KONTRAK PENGAWASAN.txt, konfigurasi_laporan.json (dibaca script)
# File laporan fisik, hasil Excel/Word/PPT/PDF, logo & foto tetap di folder pilihan pengguna.
PROYEK_DIR = os.path.join(DATA_APP, "proyek")
KUNCI_PROYEK = ("kontrak", "logo", "catatan", "kendala", "fisik", "fisik_file", "output", "mode_paket",
                "periode_minggu", "periode_bulan", "pilih_mingguan", "pilih_bulanan", "format", "tanpa_pdf",
                "riwayat", "gambar")


def _baca_json(path, bawaan=None):
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except Exception:  # noqa: BLE001
        return {} if bawaan is None else bawaan


def baca_proyek(pid):
    return _baca_json(os.path.join(PROYEK_DIR, pid, "proyek.json"))


def tulis_proyek(pid, data):
    d = os.path.join(PROYEK_DIR, pid)
    os.makedirs(d, exist_ok=True)
    tmp = os.path.join(d, "proyek.json.tmp")
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    os.replace(tmp, os.path.join(d, "proyek.json"))


def daftar_proyek():
    """[{id, nama, dibuat, diubah, n_file, terakhir}] urut terakhir diubah."""
    hasil = []
    if os.path.isdir(PROYEK_DIR):
        for pid in os.listdir(PROYEK_DIR):
            if not os.path.isfile(os.path.join(PROYEK_DIR, pid, "proyek.json")):
                continue
            d = baca_proyek(pid)
            r = d.get("riwayat") or {}
            hasil.append({"id": pid, "nama": d.get("nama") or pid, "dibuat": d.get("dibuat", ""),
                          "diubah": d.get("diubah", ""), "n_file": len(d.get("fisik_file") or []),
                          "terakhir": (f"{r.get('laporan', '')} ({r.get('waktu', '')})" if r.get("laporan") else "")})
    return sorted(hasil, key=lambda x: x["diubah"], reverse=True)


def proyek_baru(nama, isi=None):
    """Buat folder proyek baru; kembalikan id-nya."""
    dasar = re.sub(r"[^\w-]+", "_", nama).strip("_")[:30] or "proyek"
    pid, i = dasar, 2
    while os.path.exists(os.path.join(PROYEK_DIR, pid)):
        pid, i = f"{dasar}_{i}", i + 1
    kini = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    data = {"fisik_file": []}
    data.update(isi or {})
    data.update(nama=nama, dibuat=kini, diubah=kini)
    tulis_proyek(pid, data)
    return pid


def pindah_ke_proyek(cfg):
    """Versi lama (tanpa proyek): isian GUI + form/konfigurasi/logo di folder data app -> 'Proyek 1'."""
    isi = {k: cfg.pop(k) for k in KUNCI_PROYEK if k in cfg}
    nama = ""
    for x in isi.get("fisik_file") or []:
        nama = bl.nama_folder(os.path.dirname(x.get("path", ""))) if x.get("path") else ""
        if nama:
            break
    # logo: tetap merujuk file asli; bila file asli sudah tidak ada, rujuk salinan versi lama di folder data
    logo = dict(isi.get("logo") or {})
    for key in list(logo) + [k for k in ("logo_perusahaan", "logo_opd", "tanda tangan direktur") if k not in logo]:
        if not (logo.get(key) and os.path.exists(logo[key])):
            lama = bl.cari_gambar(os.path.join(DATA_APP, "src"), key)
            if lama:
                logo[key] = lama
    if logo:
        isi["logo"] = logo
    pid = proyek_baru(nama or "Proyek 1", isi)
    d = os.path.join(PROYEK_DIR, pid)
    for nm in (bl.FORM_KONTRAK, "konfigurasi_laporan.json"):  # data teks (bukan gambar)
        if os.path.isfile(os.path.join(DATA_APP, nm)):
            shutil.copyfile(os.path.join(DATA_APP, nm), os.path.join(d, nm))
    return pid


def python_exe():
    exe = sys.executable
    if IS_WIN and exe.lower().endswith("pythonw.exe"):
        kand = exe[:-len("pythonw.exe")] + "python.exe"
        if os.path.exists(kand):
            return kand
    return exe


class _PenulisAntrian(io.TextIOBase):
    """Pengganti sys.stdout saat script dijalankan di dalam proses (.exe): kirim baris ke log GUI."""
    def __init__(self, q):
        self.q, self.buf = q, ""

    def write(self, teks):
        self.buf += teks
        while True:
            m = re.search(r"[\r\n]", self.buf)
            if not m:
                break
            baris, pemisah, self.buf = self.buf[:m.start()], m.group(0), self.buf[m.end():]
            if baris:
                self.q.put(("baris", baris, pemisah == "\r"))
        return len(teks)

    def flush(self):
        if self.buf:
            self.q.put(("baris", self.buf, False))
            self.buf = ""


class ProsesDalam:
    """Menjalankan main() buat_laporan / buat_ppt / ai_lokal di thread (mode .exe, tanpa Python terpisah)."""
    _kunci = threading.Lock()

    def __init__(self, q, modul, args, hasil):
        self.q, self.modul, self.args, self.hasil = q, modul, args, hasil
        self.berhenti = False
        threading.Thread(target=self._kerja, daemon=True).start()

    def terminate(self):  # thread tidak bisa dibunuh paksa; proses dibiarkan selesai
        self.berhenti = True

    def _kerja(self):
        import importlib
        import traceback
        kode = 0
        with ProsesDalam._kunci:
            lama = sys.stdout, sys.stderr, sys.argv
            penulis = _PenulisAntrian(self.q)
            sys.stdout = sys.stderr = penulis
            sys.argv = [self.modul + ".py"] + list(self.args)
            com = None
            try:
                if IS_WIN:
                    try:
                        import pythoncom
                        pythoncom.CoInitialize()
                        com = pythoncom
                    except Exception:
                        pass
                importlib.import_module(self.modul).main()
            except SystemExit as e:
                if isinstance(e.code, str):
                    print(e.code)
                    kode = 1
                else:
                    kode = e.code or 0
            except Exception:
                traceback.print_exc()
                kode = 1
            finally:
                if com:
                    com.CoUninitialize()
                penulis.flush()
                sys.stdout, sys.stderr, sys.argv = lama
        self.q.put(("selesai", kode, self.hasil))


class JendelaInput(ui.Jendela):
    """Input progres mingguan: isi volume 'minggu ini' per item, simpan ke sheet Mingguan."""
    KOLOM = (("no", "No", 45, "center"), ("nama", "Uraian pekerjaan", 330, "w"), ("sat", "Sat", 50, "center"),
             ("vol", "Volume", 80, "e"), ("lalu", "s/d lalu", 80, "e"), ("ini", "Minggu ini ✎", 95, "e"),
             ("sd", "s/d ini", 80, "e"), ("pct", "% item", 70, "e"))

    def __init__(self, app, paket):
        super().__init__(app)
        self.app, self.paket, self.baris, self.ubah = app, paket, [], {}
        self.title("Input progres mingguan")
        self.geometry("980x640")
        self.transient(app)
        atas = ttk.Frame(self, padding=8)
        atas.pack(fill="x")
        ttk.Label(atas, text="Paket").pack(side="left")
        self.v_pk = tk.StringVar(value=paket[0][0])
        cb = ttk.Combobox(atas, textvariable=self.v_pk, values=[p[0] for p in paket], state="readonly", width=28)
        cb.pack(side="left", padx=6)
        cb.bind("<<ComboboxSelected>>", lambda e: self.muat_minggu())
        ttk.Label(atas, text="Minggu ke-").pack(side="left", padx=(12, 0))
        self.v_mg = tk.StringVar()
        self.cb_mg = ttk.Combobox(atas, textvariable=self.v_mg, state="readonly", width=8)
        self.cb_mg.pack(side="left", padx=6)
        self.cb_mg.bind("<<ComboboxSelected>>", lambda e: self.muat_tabel())
        self.lbl = ttk.Label(atas, text="", style="Sub.TLabel")
        self.lbl.pack(side="left", padx=12)
        self.tv = ttk.Treeview(self, columns=[k for k, *_ in self.KOLOM], show="headings", selectmode="extended")
        for k, judul, w, anc in self.KOLOM:
            self.tv.heading(k, text=judul)
            self.tv.column(k, width=w, anchor=anc, stretch=k == "nama")
        self.tv.tag_configure("ubah", foreground="#1F3864", font=("Segoe UI", 9, "bold"))
        self.tv.tag_configure("lebih", foreground="#C62828", font=("Segoe UI", 9, "bold"))
        self.tv.tag_configure("kunci", foreground="#A6A6A6")
        sb = ttk.Scrollbar(self, orient="vertical", command=self.tv.yview)
        self.tv.configure(yscrollcommand=sb.set)
        self.tv.pack(side="top", fill="both", expand=True, padx=(8, 0))
        sb.place(in_=self.tv, relx=1.0, rely=0, relheight=1.0, anchor="ne")
        self.tv.bind("<Double-1>", self.edit)
        self.tv.bind("<Return>", self.edit)
        bawah = ttk.Frame(self, padding=8)
        bawah.pack(fill="x")
        ttk.Label(bawah, text="Klik dua kali kolom 'Minggu ini' untuk mengisi volume. Kosongkan untuk menghapus.",
                  style="Kecil.TLabel").pack(side="left")
        ttk.Button(bawah, text="Simpan ke laporan fisik", style="Aksi.TButton", command=self.simpan).pack(side="right")
        ttk.Button(bawah, text="Selesaikan item terpilih", command=self.selesaikan).pack(side="right", padx=6)
        self.muat_minggu()

    def file(self):
        return dict(self.paket)[self.v_pk.get()]

    def _latar(self, kerja, selesai):
        self.lbl.configure(text="memuat…")
        self.configure(cursor="watch")

        def jalan():
            try:
                hasil = kerja()
                self.after(0, lambda: (self.configure(cursor=""), selesai(hasil)))
            except BaseException as e:  # noqa: B036  (SystemExit dari pembaca)
                pesan = str(e) or e.__class__.__name__
                self.after(0, lambda: (self.configure(cursor=""), self.lbl.configure(text=""),
                                       messagebox.showerror("Laporan fisik", pesan, parent=self)))
        threading.Thread(target=jalan, daemon=True).start()

    def muat_minggu(self):
        import laporan_fisik as lf
        f = self.file()

        def ok(mt):
            self.mt = mt
            no = sorted(mt)
            self.cb_mg["values"] = [f"{bl.ROMAWI[k]} ({k})" for k in no]
            # minggu pertama yang belum ada isinya sama sekali = kandidat minggu berjalan
            self.v_mg.set(self.cb_mg["values"][-1] if no else "")
            self.muat_tabel()
        self._latar(lambda: lf.minggu_tersedia(f), ok)

    def k(self):
        m = re.search(r"\((\d+)\)", self.v_mg.get())
        return int(m.group(1)) if m else None

    def muat_tabel(self):
        import laporan_fisik as lf
        k, f = self.k(), self.file()
        if not k:
            return
        if self.ubah and not messagebox.askyesno("Perubahan belum disimpan", "Buang isian yang belum disimpan?",
                                                 parent=self):
            return

        def ok(res):
            self.sheet, self.baris = res
            self.ubah = {}
            self.isi_tabel()
            terisi = sum(1 for r in self.baris if r["ini"])
            self.lbl.configure(text=f"sheet '{self.sheet}' • {len(self.baris)} item • {terisi} terisi minggu ini")
        self._latar(lambda: lf.baca_input_minggu(f, k, self.mt.get(k)), ok)

    @staticmethod
    def _f(v, dec=3):
        return "" if v is None else (f"{v:,.{dec}f}".replace(",", "_").replace(".", ",").replace("_", "."))

    def isi_tabel(self):
        self.tv.delete(*self.tv.get_children())
        for i, r in enumerate(self.baris):
            self.tv.insert("", "end", iid=str(i))
            self.segarkan(i)

    def segarkan(self, i):
        r = self.baris[i]
        ini = self.ubah.get(i, r["ini"])
        sd = (r["lalu"] or 0) + (ini or 0)
        pct = sd / r["volume"] * 100 if r["volume"] else None
        tag = ("kunci",) if r["rumus"] else (("lebih",) if r["volume"] and sd > r["volume"] * 1.0001
                                             else (("ubah",) if i in self.ubah else ()))
        self.tv.item(str(i), values=(r["no"], r["nama"], r["satuan"], self._f(r["volume"]), self._f(r["lalu"]),
                                     self._f(ini), self._f(sd), self._f(pct, 2)), tags=tag)

    def edit(self, ev=None):
        sel = self.tv.focus() or (self.tv.selection() or [None])[0]
        if not sel:
            return
        i = int(sel)
        if self.baris[i]["rumus"]:
            messagebox.showinfo("Terkunci", "Sel minggu ini untuk item ini berisi rumus di Excel; tidak diubah.",
                                parent=self)
            return
        x, y, w, h = self.tv.bbox(sel, "ini")
        e = ttk.Entry(self.tv, justify="right")
        nilai = self.ubah.get(i, self.baris[i]["ini"])
        e.insert(0, "" if nilai is None else ("%g" % nilai).replace(".", ","))
        e.select_range(0, "end")
        e.place(x=x, y=y, width=w, height=h)
        e.focus_set()

        def selesai(simpan=True):
            if simpan:
                t = e.get().strip().replace(".", "").replace(",", ".") if "," in e.get() else e.get().strip()
                try:
                    v = None if t == "" else float(t)
                    if v is not None and v < 0:
                        raise ValueError
                except ValueError:
                    messagebox.showerror("Angka", f"Bukan angka volume yang benar: {e.get()}", parent=self)
                    return
                if v != self.baris[i]["ini"]:
                    self.ubah[i] = v
                else:
                    self.ubah.pop(i, None)
                self.segarkan(i)
            e.destroy()
            if simpan and i + 1 < len(self.baris):
                self.tv.focus(str(i + 1))
                self.tv.selection_set(str(i + 1))
        e.bind("<Return>", lambda ev: selesai(True))
        e.bind("<Tab>", lambda ev: selesai(True))
        e.bind("<Escape>", lambda ev: selesai(False))
        e.bind("<FocusOut>", lambda ev: selesai(True))

    def selesaikan(self):
        for sel in self.tv.selection():
            i = int(sel)
            r = self.baris[i]
            if r["rumus"] or not r["volume"]:
                continue
            sisa = max(r["volume"] - (r["lalu"] or 0), 0)
            self.ubah[i] = round(sisa, 6)
            self.segarkan(i)

    def simpan(self):
        import laporan_fisik as lf
        if not self.ubah:
            messagebox.showinfo("Simpan", "Belum ada isian yang diubah.", parent=self)
            return
        lebih = [self.baris[i]["nama"][:40] for i, v in self.ubah.items()
                 if v and self.baris[i]["volume"] and (self.baris[i]["lalu"] or 0) + v > self.baris[i]["volume"] * 1.0001]
        teks = (f"Tulis {len(self.ubah)} isian minggu {bl.ROMAWI[self.k()]} ke sheet '{self.sheet}'?\n\n"
                f"File asli dicadangkan dulu ke folder _cadangan."
                + ("\n\nPERHATIAN, melebihi volume:\n- " + "\n- ".join(lebih[:6]) if lebih else "")
                + ("\n\nSetelah itu Excel menghitung ulang & menyimpan file (Excel harus tertutup)." if IS_WIN else
                   "\n\nBuka file di Excel lalu Simpan sekali agar kurva S & total ikut terhitung."))
        if not messagebox.askokcancel("Simpan progres", teks, parent=self):
            return
        f, sheet = self.file(), self.sheet
        nilai = {self.baris[i]["sel"]: v for i, v in self.ubah.items()}
        q = self.app.q

        def kerja():
            q.put(("baris", f"▶ Input progres minggu {bl.ROMAWI[self.k()]} — {os.path.basename(f)}", False))
            cad = lf.tulis_progres(f, sheet, nilai)
            q.put(("baris", f"  {len(nilai)} sel ditulis ke '{sheet}'. Cadangan: {cad}", False))
            if IS_WIN:
                q.put(("baris", "  Excel menghitung ulang…", False))
                ok = lf.hitung_ulang(f)
                q.put(("baris", "  Selesai: nilai rumus diperbarui." if ok else
                       "  * Buka file di Excel lalu Simpan sekali agar total ikut terhitung.", False))
            return cad

        def ok(cad):
            self.ubah = {}
            messagebox.showinfo("Tersimpan", f"Progres tersimpan.\nCadangan: {cad}", parent=self)
            self.muat_tabel()
        self._latar(kerja, ok)


class JendelaGenerate(ui.Jendela):
    """Generate laporan harian / mingguan / bulanan / kurva S dari template sheet laporan fisik."""
    JENIS = (("harian", "Laporan harian", "template harian bawaan; volume minggu ini dibagi ke hari kerja"),
             ("mingguan", "Laporan mingguan", "segera hadir"),
             ("bulanan", "Laporan bulanan", "segera hadir"),
             ("kurva", "Kurva S", "segera hadir"))
    AKTIF = ("harian",)

    def __init__(self, app, arg):
        super().__init__(app)
        self.app, self.arg = app, arg
        c = app.cfg.get("generate", {})
        self.title("Generate laporan dari laporan fisik")
        self.transient(app)
        f = ttk.Frame(self, padding=12)
        f.pack(fill="both", expand=True)
        ttk.Label(f, text="Laporan yang dibuat", font=("Segoe UI", 10, "bold"), foreground="#1F3864").grid(
            row=0, column=0, columnspan=3, sticky="w")
        self.v = {}
        for i, (k, judul, ket) in enumerate(self.JENIS, 1):
            self.v[k] = tk.BooleanVar(value=k in self.AKTIF)
            ttk.Checkbutton(f, text=judul, variable=self.v[k],
                            state="normal" if k in self.AKTIF else "disabled").grid(row=i, column=0, sticky="w")
            ttk.Label(f, text=ket, style="Kecil.TLabel").grid(row=i, column=1, columnspan=2, sticky="w", padx=8)
        r = len(self.JENIS) + 1
        ttk.Label(f, text="Periode", font=("Segoe UI", 10, "bold"), foreground="#1F3864").grid(
            row=r, column=0, sticky="w", pady=(10, 0))
        self.v_mg = tk.StringVar(value=c.get("minggu", "terakhir"))
        self.v_bl = tk.StringVar(value=c.get("bulan", "terakhir"))
        for j, (lbl, var, ket) in enumerate((("Minggu ke-", self.v_mg, "minggu laporan fisik yang dibuat hariannya"),)):
            ttk.Label(f, text=lbl).grid(row=r + 1 + j, column=0, sticky="w", pady=2)
            ttk.Combobox(f, textvariable=var, values=["terakhir", "semua"], width=12).grid(
                row=r + 1 + j, column=1, sticky="w", padx=8)
            ttk.Label(f, text=ket, style="Kecil.TLabel").grid(row=r + 1 + j, column=2, sticky="w")
        ttk.Label(f, text="Tulis 7 · 5-7 · 1,3,5 · terakhir · semua", style="Kecil.TLabel").grid(
            row=r + 4, column=1, columnspan=2, sticky="w", padx=8)
        fl = ttk.Frame(f)
        fl.grid(row=r + 10, column=0, columnspan=3, sticky="ew", pady=(10, 0))
        ttk.Label(fl, text="Tanggal libur (harian)", font=("Segoe UI", 10, "bold"), foreground="#1F3864").pack(anchor="w")
        ttk.Label(fl, text="Semua hari dihitung hari kerja (termasuk Minggu), kecuali tanggal di daftar ini.",
                  style="Kecil.TLabel").pack(anchor="w")
        bl_ = ttk.Frame(fl)
        bl_.pack(fill="x", pady=(2, 0))
        ttk.Label(bl_, text="Tanggal").pack(side="left")
        self.v_tl = tk.StringVar()
        ttk.Entry(bl_, textvariable=self.v_tl, width=14).pack(side="left", padx=4)
        ttk.Label(bl_, text="Keterangan").pack(side="left")
        self.v_kl = tk.StringVar()
        ttk.Entry(bl_, textvariable=self.v_kl, width=22).pack(side="left", padx=4)
        ttk.Button(bl_, text="Tambah", command=self.tambah_libur).pack(side="left")
        bl2 = ttk.Frame(fl)
        bl2.pack(fill="x", pady=(4, 0))
        self.lb_libur = tk.Listbox(bl2, height=4, font=("Segoe UI", 9))
        self.lb_libur.pack(side="left", fill="x", expand=True)
        ttk.Button(bl2, text="Hapus", command=self.hapus_libur).pack(side="left", padx=4, anchor="n")
        ttk.Label(fl, text="Format tanggal: 17-08-2026 atau 17 Agustus 2026", style="Kecil.TLabel").pack(anchor="w")
        self.libur = list(app.cfg.get("libur", []))
        self._isi_libur()
        fa = ttk.Frame(f)
        fa.grid(row=r + 11, column=0, columnspan=3, sticky="ew", pady=(10, 0))
        ttk.Label(fa, text="RAB perencanaan / file analisa (harian)", font=("Segoe UI", 10, "bold"),
                  foreground="#1F3864").pack(anchor="w")
        baris = ttk.Frame(fa)
        baris.pack(fill="x")
        # bawaan: file analisa yang dipilih saat Buat MC-0 (RAB perencanaan)
        self.v_ahsp = tk.StringVar(value=c.get("ahsp", "") or app.cfg.get("lengkap", {}).get("analisa", ""))
        ttk.Entry(baris, textvariable=self.v_ahsp, width=48).pack(side="left", fill="x", expand=True)
        ttk.Button(baris, text="Pilih…", command=self.pilih_ahsp).pack(side="left", padx=4)
        ttk.Button(baris, text="Buat template", command=self.buat_ahsp).pack(side="left")
        ttk.Label(fa, text="RAB perencanaan (harga satuan ber-link ke sheet analisa; terisi dari file analisa saat "
                           "Buat MC-0): tiap item Mingguan dicocokkan per baris lalu ke analisanya. Item yang tidak "
                           "terpasang / tanpa file: AHSP Cipta Karya SE 30/2025 bawaan (tebakan dari nama, satuan, "
                           "harga). Kebutuhan bahan & upah per minggu di sheet 'Breakdown Analisa'; bahan didrop H-1 "
                           "(bukan hari Minggu / libur) bila stok kurang — pasir/batu per truk 8 m3, lainnya per "
                           "satuan beli, dibulatkan ke atas.",
                  style="Kecil.TLabel", wraplength=470, justify="left").pack(anchor="w")
        self.v_alat_ai = tk.BooleanVar(value=c.get("alat_ai", False))
        model = app.v_model.get().strip() if hasattr(app, "v_model") else ""
        self.model_ai = model if model and model != TANPA_AI else "qwen3:4b-instruct"
        ttk.Checkbutton(fa, text=f"Alat ditalar AI lokal ({self.model_ai}); aturan bawaan bila AI mati",
                        variable=self.v_alat_ai).pack(anchor="w", pady=(6, 0))
        ttk.Label(f, text="Output", font=("Segoe UI", 10, "bold"), foreground="#1F3864").grid(
            row=r + 5, column=0, sticky="w", pady=(10, 0))
        ttk.Label(f, text="1 file Excel per paket: 1 sheet per minggu (1 halaman per hari) + sheet noted").grid(
            row=r + 6, column=0, columnspan=3, sticky="w")
        self.v_gabung = tk.StringVar(value=c.get("output", "gabung"))
        # pilihan digabung/dipisah aktif lagi saat laporan mingguan/bulanan/kurva S dibuka (sekarang hanya harian)
        self.v_pdf = tk.BooleanVar(value=c.get("pdf", True))
        ttk.Checkbutton(f, text="Buat juga PDF (Excel di Windows / LibreOffice)", variable=self.v_pdf).grid(
            row=r + 8, column=0, columnspan=3, sticky="w", pady=(4, 0))
        ttk.Label(f, text="Hasil berupa file Excel baru per paket; file laporan fisik asli tidak diubah.",
                  style="Kecil.TLabel").grid(row=r + 9, column=0, columnspan=3, sticky="w", pady=(6, 0))
        ttk.Button(f, text="Generate", style="Aksi.TButton", command=self.mulai).grid(
            row=r + 12, column=2, sticky="e", pady=(10, 0))

    def _isi_libur(self):
        self.lb_libur.delete(0, "end")
        self.libur.sort(key=lambda x: x[0])
        for iso, ket in self.libur:
            t = dt.datetime.strptime(iso, "%Y-%m-%d")
            self.lb_libur.insert("end", f"{HARI_ID[t.weekday()]}, {t.day:02d} {bl.BULAN[t.month - 1]} {t.year}" + (f"  —  {ket}" if ket else ""))

    def tambah_libur(self):
        t = bl.parse_tgl(self.v_tl.get().strip())
        if not t:
            messagebox.showerror("Tanggal libur", "Tulis tanggal seperti 17-08-2026 atau 17 Agustus 2026.", parent=self)
            return
        iso = t.strftime("%Y-%m-%d")
        self.libur = [x for x in self.libur if x[0] != iso] + [[iso, self.v_kl.get().strip()]]
        self.v_tl.set("")
        self.v_kl.set("")
        self._isi_libur()

    def hapus_libur(self):
        for i in reversed(self.lb_libur.curselection()):
            del self.libur[i]
        self._isi_libur()

    def pilih_ahsp(self):
        p = filedialog.askopenfilename(title="Pilih file AHSP (template aplikasi atau workbook AHSP Cipta Karya)",
                                       filetypes=[("Excel", "*.xlsx")], parent=self)
        if p:
            self.v_ahsp.set(os.path.normpath(p))

    def buat_ahsp(self):
        p = self.v_ahsp.get().strip() or os.path.join(DATA_APP, "AHSP.xlsx")
        if os.path.exists(p) and not messagebox.askyesno("AHSP", f"File sudah ada:\n{p}\n\nBuat file baru dengan nama "
                                                                  "lain? (Tidak = buka file yang ada)", parent=self):
            buka(p)
            return
        if os.path.exists(p):
            p = filedialog.asksaveasfilename(title="Simpan template AHSP", defaultextension=".xlsx",
                                             initialfile="AHSP baru.xlsx", parent=self)
            if not p:
                return
        os.makedirs(os.path.dirname(p), exist_ok=True)
        self.v_ahsp.set(p)
        self.app.jalankan(self.arg + ["--buat-ahsp", p], "Buat template AHSP")

    def mulai(self):
        jenis = [k for k, v in self.v.items() if v.get()]
        if not jenis:
            messagebox.showerror("Generate", "Pilih minimal satu laporan.", parent=self)
            return
        for spec in (self.v_mg.get(), self.v_bl.get()):
            try:
                bl.pilih_periode(spec or "terakhir", range(1, len(bl.ROMAWI)))
            except SystemExit as e:
                messagebox.showerror("Periode", str(e), parent=self)
                return
        self.app.cfg["generate"] = {"jenis": jenis, "minggu": self.v_mg.get().strip(), "bulan": self.v_bl.get().strip(),
                                    "output": self.v_gabung.get(),
                                    "pdf": self.v_pdf.get(), "ahsp": self.v_ahsp.get().strip(),
                                    "alat_ai": self.v_alat_ai.get()}
        a = self.arg + ["--generate", ",".join(jenis), "--minggu", self.v_mg.get().strip() or "terakhir",
                        "--bulan", self.v_bl.get().strip() or "terakhir"]
        self.app.cfg["libur"] = self.libur
        if self.libur:
            a += ["--libur", "; ".join(f"{iso}={ket}" if ket else iso for iso, ket in self.libur)]
        if self.v_gabung.get() == "pisah":
            a.append("--pisah")
        if not self.v_pdf.get():
            a.append("--tanpa-pdf")
        if self.v_ahsp.get().strip() and os.path.exists(self.v_ahsp.get().strip()):
            a += ["--ahsp", self.v_ahsp.get().strip()]
        if self.v_alat_ai.get():
            a += ["--alat-ai", "--model", self.model_ai]
        self.destroy()
        self.app.jalankan(a, "Generate laporan fisik")


class JendelaUpdate(ui.Jendela):
    """Unduh exe baru (progres), lalu pasang & buka ulang aplikasi."""

    def __init__(self, app, info):
        super().__init__(app)
        self.app, self.info, self.batal = app, info, False
        self.title("Update aplikasi")
        self.transient(app)
        self.resizable(False, False)
        f = ttk.Frame(self, padding=16)
        f.pack(fill="both", expand=True)
        ttk.Label(f, text=f"Mengunduh versi {info.get('versi')} build {info['build']} …",
                  font=("Segoe UI", 10, "bold")).pack(anchor="w")
        self.pb = ttk.Progressbar(f, length=420, mode="determinate", maximum=100)
        self.pb.pack(fill="x", pady=8)
        self.l = ttk.Label(f, text="", style="Kecil.TLabel")
        self.l.pack(anchor="w")
        self.b = ttk.Button(f, text="Batal", command=self._batal)
        self.b.pack(anchor="e", pady=(8, 0))
        self.protocol("WM_DELETE_WINDOW", self._batal)
        self.grab_set()
        threading.Thread(target=self._kerja, daemon=True).start()

    def _batal(self):
        self.batal = True

    def _progres(self, n, total):
        def ubah():
            if total:
                self.pb.configure(value=n * 100 / total)
            self.l.configure(text=f"{n / 1048576:.1f} MB" + (f" dari {total / 1048576:.1f} MB" if total else ""))
        self.after(0, ubah)

    def _kerja(self):
        import pembaru
        try:
            baru = pembaru.unduh(self.info, self._progres, lambda: self.batal)
            self.after(0, lambda: self._pasang(baru))
        except Exception as e:  # noqa: BLE001
            self.after(0, lambda e=e: self._gagal(e))  # e dihapus Python setelah blok except

    def _gagal(self, e):
        self.grab_release()
        self.destroy()
        if str(e) != "dibatalkan":
            messagebox.showerror("Update", f"Update gagal:\n{e}\n\nCoba lagi nanti, atau download manual dari "
                                 f"github.com/{__import__('pembaru').REPO_RILIS}/releases", parent=self.app)

    def _pasang(self, baru):
        import pembaru
        self.l.configure(text="Memasang & membuka ulang aplikasi …")
        self.update()
        try:
            pembaru.pasang(baru)
        except Exception as e:  # noqa: BLE001
            self.grab_release()
            self.destroy()
            messagebox.showerror("Update", f"Tidak bisa mengganti file aplikasi:\n{e}\n\nFile baru tersimpan di:\n"
                                 f"{baru}\nTutup aplikasi lalu ganti 'Civil AI Workspace.exe' dengan file itu "
                                 "(hapus akhiran .baru).", parent=self.app)
            return
        self.app._simpan()
        self.app.destroy()
        os._exit(0)


KOP = (("kop_dinas", "Kop dinas", "--kop-dinas"), ("kop_kontraktor", "Kop kontraktor", "--kop-kontraktor"),
       ("kop_pengawas", "Kop pengawas", "--kop-pengawas"))


def arg_logo(app, kop=None):
    """Argumen CLI gambar kop dinas / kontraktor / pengawas untuk sampul (disimpan per proyek di form Buat MC-0).
    Tanpa gambar, sampul memakai nama dari data kontrak."""
    a, c = [], app.cfg.get("lengkap", {})
    for key, _, opsi in KOP:
        p = (kop or {}).get(key, c.get(key, "")) or ""
        if p and os.path.exists(p):
            a += [opsi, p]
    return a


class PilihSheet(ui.Jendela):
    """Tanya sheet mana yang dipakai sebagai RAB. self.hasil = nama sheet atau None (batal)."""

    def __init__(self, induk, nama_file, daftar, terakhir="", jenis="RAB"):
        super().__init__(induk)
        self.hasil = None
        self.title(f"Pilih sheet {jenis}")
        self.transient(induk)
        f = ttk.Frame(self, padding=12)
        f.pack(fill="both", expand=True)
        ttk.Label(f, text=f"Sheet mana di '{nama_file}' yang dipakai sebagai {jenis}?",
                  font=("Segoe UI", 10, "bold"), foreground="#1F3864").pack(anchor="w")
        ttk.Label(f, text="✓ = tabel (kolom volume / satuan / harga) terdeteksi. Pilihan otomatis sudah "
                          "ditandai; ganti bila salah.", style="Kecil.TLabel").pack(anchor="w", pady=(2, 6))
        self.daftar, self.terakhir = daftar, terakhir
        self.tv = ttk.Treeview(f, columns=("nama", "tabel", "item"), show="headings", height=12,
                               selectmode="browse")
        for k, lb, w, a in (("nama", "Sheet", 260, "w"), ("tabel", "Tabel RAB", 210, "w"),
                            ("item", "Baris volume", 90, "e")):
            self.tv.heading(k, text=lb)
            self.tv.column(k, width=w, anchor=a)
        self.tv.tag_configure("redup", foreground="#9E9E9E")
        self.tv.tag_configure("saran", background="#E2EFDA")
        self.tv.pack(fill="both", expand=True)
        self.tv.bind("<Double-1>", lambda e: self._ok())
        self.tv.bind("<<TreeviewSelect>>", lambda e: self._kelompok())
        self.f_kel = ttk.LabelFrame(f, text="Kolom harga yang dipakai", padding=6)
        self.v_kel = tk.IntVar(value=-1)
        n_sembunyi = sum(not d["terlihat"] for d in daftar)
        self.v_semua = tk.BooleanVar(value=any(not d["terlihat"] and d["nama"] == terakhir for d in daftar))
        if n_sembunyi:
            ttk.Checkbutton(f, text=f"Tampilkan sheet tersembunyi ({n_sembunyi})", variable=self.v_semua,
                            command=self._isi).pack(anchor="w", pady=(4, 0))
        self._isi()
        self.f_bawah = bb = ttk.Frame(f)
        bb.pack(fill="x", pady=(10, 0))
        ttk.Button(bb, text="Batal", command=self.destroy).pack(side="right")
        ttk.Button(bb, text="Pakai sheet ini", style="Aksi.TButton", command=self._ok).pack(side="right", padx=6)
        self._kelompok()
        self.update_idletasks()
        x = induk.winfo_rootx() + max(0, (induk.winfo_width() - self.winfo_width()) // 2)
        y = induk.winfo_rooty() + max(0, (induk.winfo_height() - self.winfo_height()) // 3)
        self.geometry(f"+{x}+{y}")
        self.grab_set()
        self.wait_window()

    def _isi(self):
        sel = self.tv.selection()
        lama = str(self.tv.item(sel[0], "values")[0]) if sel else self.terakhir
        self.tv.delete(*self.tv.get_children())
        pilih = None
        for d in self.daftar:
            if not d["terlihat"] and not self.v_semua.get():
                continue
            ket = ("✓ terdeteksi" if d["tabel"] else "—") + ("" if d["terlihat"] else "  (tersembunyi)")
            tag = ("saran",) if d["saran"] else (() if d["tabel"] else ("redup",))
            iid = self.tv.insert("", "end", values=(d["nama"], ket, d["item"] or ""), tags=tag)
            if d["nama"] == lama or (pilih is None and d["saran"]):
                pilih = iid
        if pilih:
            self.tv.selection_set(pilih)
            self.tv.see(pilih)

    def _kelompok(self):
        """Sheet dengan beberapa kelompok harga (HPS / penawaran / negosiasi): tanya kolom harga mana."""
        if not hasattr(self, "f_bawah"):
            return
        for w in self.f_kel.winfo_children():
            w.destroy()
        sel = self.tv.selection()
        nama = str(self.tv.item(sel[0], "values")[0]) if sel else ""
        kel = next((d.get("kelompok") or [] for d in self.daftar if d["nama"] == nama), [])
        if len(kel) < 2:
            self.f_kel.pack_forget()
            self.v_kel.set(-1)
            return
        ttk.Label(self.f_kel, text="Sheet ini punya beberapa kelompok harga. Harga satuan & jumlah SEBELUM pajak "
                                   "dari kelompok terpilih yang dipakai (bawaan: paling kanan = hasil akhir).",
                  style="Kecil.TLabel", wraplength=560, justify="left").pack(anchor="w")
        self.v_kel.set(len(kel) - 1)
        for i, g in enumerate(kel):
            pj = f", PPN {g['tarif'] * 100:g}% per item" if g.get("tarif") else ""
            ttk.Radiobutton(self.f_kel, text=f"{g['nama']}  —  total sebelum pajak Rp {g['total']:,.0f}{pj}",
                            value=i, variable=self.v_kel).pack(anchor="w")
        self.f_kel.pack(fill="x", pady=(8, 0), before=self.f_bawah)

    def _ok(self):
        sel = self.tv.selection()
        if not sel:
            messagebox.showinfo("Pilih sheet RAB", "Pilih salah satu sheet.", parent=self)
            return
        self.hasil = str(self.tv.item(sel[0], "values")[0])
        self.kelompok = self.v_kel.get() if self.v_kel.get() >= 0 else None
        self.destroy()


class JendelaKurvaS(ui.Jendela):
    """Buat Kurva S dari MC-0: pilih file → scan → pilih sheet MC-0 → jadwal otomatis (bisa dikoreksi) → TS."""
    AWALAN_MC0 = ("MC O", "MC-0", "MC 0", "MC0", "MC.0", "MC.O", "MC-O")

    def __init__(self, app):
        super().__init__(app)
        import jadwal as jd
        self.app, self.jd = app, jd
        self.baris, self.minggu, self.data = [], [], {}
        c = app.cfg.get("kurva", {})
        self.title("Buat Kurva S (dari MC-0)")
        self.transient(app)
        self.geometry("1180x760")
        f = ttk.Frame(self, padding=10)
        f.pack(fill="both", expand=True)
        # file
        ff = ttk.Frame(f)
        ff.pack(fill="x")
        ttk.Label(ff, text="File MC-0", width=12).pack(side="left")
        self.v_file = tk.StringVar(value=c.get("file", ""))
        ttk.Entry(ff, textvariable=self.v_file).pack(side="left", fill="x", expand=True, padx=6)
        ttk.Button(ff, text="Pilih…", command=self._pilih).pack(side="left")
        self.b_scan = ttk.Button(ff, text="Scan", style="Aksi.TButton", command=self.scan)
        self.b_scan.pack(side="left", padx=(6, 0))
        self.l_info = ttk.Label(f, text="Pilih file Excel berisi sheet MC-0 lalu Scan.", style="Kecil.TLabel")
        self.l_info.pack(anchor="w", pady=(2, 6))
        # waktu
        fw = ttk.LabelFrame(f, text="Waktu pelaksanaan", padding=6)
        fw.pack(fill="x")
        self.v_mulai = tk.StringVar(value=c.get("mulai", ""))
        self.v_waktu = tk.StringVar(value=c.get("waktu", ""))
        self.v_pel = tk.StringVar(value=c.get("pemeliharaan", "180"))
        for lb, var, w in (("Tgl SPK (dd/mm/yyyy)", self.v_mulai, 14), ("Waktu (hari kalender)", self.v_waktu, 8),
                           ("Masa pemeliharaan (hari)", self.v_pel, 8)):
            ttk.Label(fw, text=lb).pack(side="left")
            ttk.Entry(fw, textvariable=var, width=w).pack(side="left", padx=(4, 14))
        ttk.Button(fw, text="Susun ulang otomatis", command=self.susun).pack(side="left")
        self.l_minggu = ttk.Label(fw, text="", style="Kecil.TLabel")
        self.l_minggu.pack(side="left", padx=10)
        # tabel + pratinjau
        tengah = ttk.Frame(f)
        tengah.pack(fill="both", expand=True, pady=6)
        kol = ("no", "uraian", "bobot", "tahap", "mulai", "durasi", "minggu")
        self.tv = ttk.Treeview(tengah, columns=kol, show="headings", selectmode="extended")
        for k_, lb, w, a in (("no", "No", 45, "center"), ("uraian", "Uraian pekerjaan", 330, "w"),
                             ("bobot", "Bobot %", 70, "e"), ("tahap", "Tahap", 95, "w"),
                             ("mulai", "Mulai mg", 70, "center"), ("durasi", "Durasi", 60, "center"),
                             ("minggu", "Minggu ke", 80, "center")):
            self.tv.heading(k_, text=lb)
            self.tv.column(k_, width=w, anchor=a, stretch=k_ == "uraian")
        self.tv.tag_configure("judul", font=("Segoe UI", 9, "bold"))
        sb = ttk.Scrollbar(tengah, orient="vertical", command=self.tv.yview)
        self.tv.configure(yscrollcommand=sb.set)
        self.tv.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")
        self.tv.bind("<<TreeviewSelect>>", lambda e: self._pilih_baris())
        kanan = ttk.Frame(tengah)
        kanan.pack(side="left", fill="y", padx=(8, 0))
        ttk.Label(kanan, text="Pratinjau kurva S rencana", font=("Segoe UI", 9, "bold"),
                  foreground="#1F3864").pack(anchor="w")
        self.kanvas = tk.Canvas(kanan, width=360, height=260, bg="white", highlightthickness=1,
                                highlightbackground="#D0D5DD")
        self.kanvas.pack()
        self.l_kum = ttk.Label(kanan, text="", style="Kecil.TLabel", wraplength=360, justify="left")
        self.l_kum.pack(anchor="w", pady=(4, 0))
        ed = ttk.LabelFrame(kanan, text="Ubah baris terpilih", padding=6)
        ed.pack(fill="x", pady=(10, 0))
        self.v_ed_mulai, self.v_ed_dur = tk.IntVar(value=1), tk.IntVar(value=1)
        ttk.Label(ed, text="Mulai minggu").grid(row=0, column=0, sticky="w")
        self.sp_mulai = ttk.Spinbox(ed, from_=1, to=99, width=5, textvariable=self.v_ed_mulai)
        self.sp_mulai.grid(row=0, column=1, padx=4)
        ttk.Label(ed, text="Durasi (minggu)").grid(row=0, column=2, sticky="w", padx=(8, 0))
        self.sp_dur = ttk.Spinbox(ed, from_=1, to=99, width=5, textvariable=self.v_ed_dur)
        self.sp_dur.grid(row=0, column=3, padx=4)
        ttk.Button(ed, text="Terapkan", command=self._terapkan).grid(row=1, column=0, columnspan=4, sticky="ew",
                                                                     pady=(6, 0))
        ttk.Label(ed, text="Bisa pilih banyak baris sekaligus (Ctrl/Shift). Setelah jadi, angka bobot per minggu "
                           "di sheet TS tetap bisa diedit di Excel.", style="Kecil.TLabel", wraplength=330,
                  justify="left").grid(row=2, column=0, columnspan=4, sticky="w", pady=(6, 0))
        # simpan
        fs = ttk.Frame(f)
        fs.pack(fill="x")
        self.v_simpan = tk.StringVar(value=c.get("simpan", "baru"))
        ttk.Radiobutton(fs, text="File baru di folder:", value="baru", variable=self.v_simpan).pack(side="left")
        self.v_out = tk.StringVar(value=c.get("output", ""))
        ttk.Entry(fs, textvariable=self.v_out, width=45).pack(side="left", padx=4)
        ttk.Button(fs, text="Pilih…", command=lambda: app.pilih_folder(self.v_out, "Folder hasil")).pack(side="left")
        ttk.Radiobutton(fs, text="Tambahkan sheet TS ke file MC-0 (dicadangkan dulu)", value="sama",
                        variable=self.v_simpan).pack(side="left", padx=(14, 0))
        ttk.Button(fs, text="Generate", style="Aksi.TButton", command=self.generate).pack(side="right")
        for v in (self.v_mulai, self.v_waktu):
            v.trace_add("write", lambda *_: self.after_idle(self._kalender))

    # ---------------------------------------------------------------- file & scan
    def _pilih(self):
        p = filedialog.askopenfilename(parent=self, filetypes=[("Excel", "*.xlsx *.xlsm *.xls")])
        if p:
            self.v_file.set(os.path.normpath(p))

    def scan(self):
        path = self.v_file.get().strip()
        if not os.path.isfile(path):
            messagebox.showerror(self.title(), "Pilih file MC-0 dulu.", parent=self)
            return
        self.b_scan.configure(state="disabled")
        self.l_info.configure(text="Memeriksa sheet di file …")
        hasil = {}

        def kerja():
            try:
                import baca_rab as br
                hasil["daftar"] = br.daftar_sheet(path, self.AWALAN_MC0)[1]
            except BaseException as e:  # noqa: BLE001
                hasil["err"] = str(e)
        th = threading.Thread(target=kerja, daemon=True)
        th.start()

        def tunggu():
            if th.is_alive():
                self.after(300, tunggu)
                return
            self.b_scan.configure(state="normal")
            if "err" in hasil:
                self.l_info.configure(text="Gagal membaca file — lihat pesan.")
                messagebox.showerror(self.title(), hasil["err"], parent=self)
                return
            dlg = PilihSheet(self, os.path.basename(path), hasil["daftar"],
                             self.app.cfg.get("kurva", {}).get("sheet", ""), jenis="MC-0")
            if dlg.hasil:
                self._baca(path, dlg.hasil, getattr(dlg, "kelompok", None))
            else:
                self.l_info.configure(text="Scan dibatalkan: sheet MC-0 belum dipilih.")
        tunggu()

    def _baca(self, path, sheet, kelompok):
        self.b_scan.configure(state="disabled")
        self.l_info.configure(text=f"Membaca sheet '{sheet}' …")
        hasil = {}

        def kerja():
            try:
                import baca_rab as br
                rab = br.baca(path, sheet=sheet, kelompok=kelompok, ikut_sembunyi=True)
                hasil["baris"] = self.jd.baris_dari_rab(rab)
                hasil["sumber"] = self.jd.sumber_rab(rab)  # untuk rumus link TS -> sheet MC-0
                hasil["data"] = self.jd.data_database(path)
            except BaseException as e:  # noqa: BLE001
                hasil["err"] = str(e)
        th = threading.Thread(target=kerja, daemon=True)
        th.start()

        def tunggu():
            if th.is_alive():
                self.after(300, tunggu)
                return
            self.b_scan.configure(state="normal")
            if "err" in hasil:
                self.l_info.configure(text="Gagal membaca MC-0 — lihat pesan.")
                messagebox.showerror(self.title(), hasil["err"], parent=self)
                return
            self.sheet = sheet
            self.baris = hasil["baris"]
            self.sumber = hasil.get("sumber")
            # data kontrak: Database di file MC-0, sisanya dari form Laporan Fisik di app
            data = dict(self.app.cfg.get("lengkap", {}).get("data", {}))
            data.update({k: v for k, v in hasil["data"].items() if v not in (None, "")})
            self.data = data
            mulai = self.jd.ke_tanggal(data.get("tglspk")) or self.jd.ke_tanggal(data.get("tglspmk"))
            if mulai:
                self.v_mulai.set(mulai.strftime("%d/%m/%Y"))
            if data.get("waktu"):
                try:
                    self.v_waktu.set(str(int(float(str(data["waktu"]).split()[0]))))
                except ValueError:
                    pass
            n = sum(1 for b in self.baris if b["jenis"] in ("item", "subitem"))
            self.l_info.configure(text=f"Sheet '{sheet}': {n} item, total bobot "
                                       f"{sum(b.get('bobot', 0) for b in self.baris):.3f} %"
                                       + ("" if hasil["data"] else "  •  sheet Database tidak ada: data kontrak "
                                          "diambil dari form Laporan Fisik"))
            self.susun()
        tunggu()

    # ---------------------------------------------------------------- jadwal
    def _kalender(self):
        self.minggu = self.jd.minggu_kalender(self.v_mulai.get().strip(), self._int(self.v_waktu.get()))
        if self.minggu:
            a, b = self.minggu[0][1], self.minggu[-1][2]
            self.l_minggu.configure(text=f"{len(self.minggu)} minggu ({a:%d/%m} – {b:%d/%m/%Y})")
        else:
            self.l_minggu.configure(text="isi tgl SPK & waktu")
        return self.minggu

    @staticmethod
    def _int(v):
        try:
            return int(float(str(v).strip()))
        except ValueError:
            return 0

    def susun(self):
        if not self.baris:
            return
        if not self._kalender():
            messagebox.showwarning(self.title(), "Isi tanggal SPK (dd/mm/yyyy) dan waktu pelaksanaan (hari).",
                                   parent=self)
            return
        for b in self.baris:
            b.pop("mulai", None)
            b.pop("durasi", None)
        self.jd.susun(self.baris, len(self.minggu))
        try:
            import pola_jadwal as pj
            b = pj.muat_bank()
            if b:
                ts = (b.get("ts_aturan") or {}).get("n_ts")
                self.l_minggu.configure(text=self.l_minggu.cget("text") + f"  •  kurva S dari pengalaman "
                                        f"{b.get('n_proyek', '?')} proyek" + (f", pola TS dari {ts} contoh" if ts else ""))
        except Exception:  # noqa: BLE001
            pass
        self._isi_tabel()

    def _isi_tabel(self):
        sel = self.tv.selection()
        self.tv.delete(*self.tv.get_children())
        for i, b in enumerate(self.baris):
            item = b["jenis"] in ("item", "subitem")
            mg = ""
            if item and b.get("mulai"):
                akhir = b["mulai"] + b["durasi"] - 1
                mg = str(b["mulai"]) if akhir == b["mulai"] else f"{b['mulai']}–{akhir}"
            ur = ("    - " if b["jenis"] == "subitem" else "") + b["uraian"]
            self.tv.insert("", "end", iid=str(i), tags=() if item else ("judul",), values=(
                b["no"], ur, f"{b['bobot']:.3f}" if item else "", b.get("tahap", "") if item else "",
                b.get("mulai", "") if item else "", b.get("durasi", "") if item else "", mg))
        for s_ in sel:
            if self.tv.exists(s_):
                self.tv.selection_add(s_)
        self._gambar()

    def _pilih_baris(self):
        sel = [self.baris[int(i)] for i in self.tv.selection() if self.baris[int(i)].get("mulai")]
        if sel:
            self.v_ed_mulai.set(sel[0]["mulai"])
            self.v_ed_dur.set(sel[0]["durasi"])

    def _terapkan(self):
        N = len(self.minggu)
        m, d = self._int(self.sp_mulai.get()), self._int(self.sp_dur.get())
        if not N or m < 1 or d < 1:
            return
        m = min(m, N)
        d = min(d, N - m + 1)
        for i in self.tv.selection():
            b = self.baris[int(i)]
            if b["jenis"] in ("item", "subitem"):
                b["mulai"], b["durasi"] = m, d
                b.pop("porsi", None)  # diubah manual: dibagi rata di minggu-minggunya
        self._isi_tabel()

    def _gambar(self):
        cv = self.kanvas
        cv.delete("all")
        N = len(self.minggu)
        if not N:
            return
        per, kum = self.jd.rencana(self.baris, N)
        W, H, ki, ka, at, ba = 360, 260, 34, 8, 10, 26
        lw, lh = W - ki - ka, H - at - ba
        for p in (0, 25, 50, 75, 100):
            y = at + lh - lh * p / 100
            cv.create_line(ki, y, W - ka, y, fill="#EEEEEE")
            cv.create_text(ki - 4, y, text=f"{p}%", anchor="e", font=("Segoe UI", 7), fill="#7F7F7F")
        bw = lw / N
        maks = max(per) or 1
        for i, v in enumerate(per):
            x0 = ki + i * bw + 1
            cv.create_rectangle(x0, at + lh - lh * v / max(maks, 25), x0 + bw - 2, at + lh, fill="#BDD7EE",
                                outline="")
            if N <= 26 or i % 2 == 0:
                cv.create_text(x0 + bw / 2 - 1, at + lh + 9, text=str(i + 1), font=("Segoe UI", 7), fill="#595959")
        titik = [(ki, at + lh)] + [(ki + (i + 1) * bw, at + lh - lh * min(v, 100) / 100) for i, v in enumerate(kum)]
        cv.create_line(*[c for p in titik for c in p], fill="#1F3864", width=2, smooth=True)
        cv.create_text(W / 2, H - 4, text="minggu ke- (batang = rencana per minggu)", font=("Segoe UI", 7),
                       fill="#7F7F7F")
        self.l_kum.configure(text="Kumulatif: " + "  ".join(f"{i + 1}:{v:.1f}" for i, v in enumerate(kum)))

    # ---------------------------------------------------------------- generate
    def generate(self):
        if not self.baris:
            messagebox.showerror(self.title(), "Scan file MC-0 dulu.", parent=self)
            return
        if not self._kalender():
            messagebox.showerror(self.title(), "Isi tanggal SPK dan waktu pelaksanaan.", parent=self)
            return
        N = len(self.minggu)
        if any(b.get("mulai") and b["mulai"] + b["durasi"] - 1 > N for b in self.baris):
            self.susun()
        path = self.v_file.get().strip()
        data = {k: (v.isoformat() if hasattr(v, "isoformat") else v) for k, v in self.data.items()}
        data["waktu"] = self.v_waktu.get().strip()
        mulai = self.jd.ke_tanggal(self.v_mulai.get().strip())
        data["tglspk"] = mulai.isoformat()  # minggu I dihitung dari tanggal SPK
        jdw = {"minggu": [[n, a.isoformat(), b.isoformat()] for n, a, b in self.minggu], "baris": self.baris,
               "data": data, "pemeliharaan": self._int(self.v_pel.get()) or 180,
               "sumber": getattr(self, "sumber", None)}
        os.makedirs(DATA_APP, exist_ok=True)
        pj = os.path.join(DATA_APP, "jadwal_kurva.json")
        with open(pj, "w", encoding="utf-8") as f:
            json.dump(jdw, f, ensure_ascii=False, indent=1, default=str)
        out = self.v_out.get().strip() or os.path.dirname(path)
        gabung = self.v_simpan.get() == "sama"
        hasil = os.path.join(DATA_APP if gabung else out, nama_hasil("TS", out))
        self.app.cfg["kurva"] = {"file": path, "sheet": getattr(self, "sheet", ""), "mulai": self.v_mulai.get(),
                                 "waktu": self.v_waktu.get(), "pemeliharaan": self.v_pel.get(),
                                 "simpan": self.v_simpan.get(), "output": self.v_out.get()}
        self.app._simpan()
        a = [os.path.join(HERE, "kurva_s.py"), "--jadwal", pj, "--output", hasil] + arg_logo(self.app)
        if str(getattr(self, "sheet", "")).strip().upper().startswith("CCO"):  # re-schedule addendum
            a += ["--nama-sheet", "TS Add"]
            hasil = os.path.join(os.path.dirname(hasil), nama_hasil("Re-Schedule", out))
            a[a.index("--output") + 1] = hasil
        if gabung:
            a += ["--gabung-ke", path]
            hasil = path
        judul = self.title()
        self.destroy()
        self.app.jalankan(a, judul, hasil=hasil)


class JendelaCCO(ui.Jendela):
    """CCO / Addendum: file MC-0 → (RAB addendum) → tabel volume/harga CCO (bisa diubah, tambah item) → sheet CCO."""
    KOL = (("no", "No", 45, "center"), ("uraian", "Uraian pekerjaan", 300, "w"), ("sat", "Sat", 45, "center"),
           ("v0", "Vol MC0", 75, "e"), ("h0", "Harga MC0", 95, "e"), ("v1", "Vol CCO ✎", 80, "e"),
           ("h1", "Harga CCO ✎", 95, "e"), ("ket", "Ket", 110, "w"))

    def __init__(self, app):
        super().__init__(app)
        import cco
        import mc100
        self.app, self.cco, self.mc100 = app, cco, mc100
        self.rows, self.ppn = [], 0.11
        c = app.cfg.get("cco", {})
        self.title("CCO / Addendum")
        self.transient(app)
        self.geometry("1100x740")
        f = ttk.Frame(self, padding=10)
        f.pack(fill="both", expand=True)
        g = ttk.Frame(f)
        g.pack(fill="x")
        self.v_file, self.v_add = tk.StringVar(value=c.get("file", "")), tk.StringVar(value=c.get("addendum", ""))
        self.v_mulai, self.v_ke = tk.StringVar(value=c.get("mulai", "")), tk.StringVar(value=c.get("ke", "I"))
        for i, (lb, var, cmd, ket) in enumerate((
                ("File MC-0", self.v_file, lambda: self._pilih(self.v_file), "file berisi sheet MC O"),
                ("RAB addendum", self.v_add, lambda: self._pilih(self.v_add), "opsional: kosong = isi volume CCO "
                                                                               "langsung di tabel"))):
            ttk.Label(g, text=lb, width=14).grid(row=i, column=0, sticky="w")
            ttk.Entry(g, textvariable=var).grid(row=i, column=1, sticky="ew", padx=6)
            ttk.Button(g, text="Pilih…", command=cmd).grid(row=i, column=2)
            ttk.Label(g, text=ket, style="Kecil.TLabel").grid(row=i, column=3, sticky="w", padx=6)
        g.columnconfigure(1, weight=1)
        h = ttk.Frame(f)
        h.pack(fill="x", pady=(6, 0))
        ttk.Label(h, text="Berlaku mulai (dd/mm/yyyy)").pack(side="left")
        ttk.Entry(h, textvariable=self.v_mulai, width=14).pack(side="left", padx=(4, 14))
        ttk.Label(h, text="Addendum ke-").pack(side="left")
        ttk.Combobox(h, textvariable=self.v_ke, values=["I", "II", "III", "IV"], width=5).pack(side="left", padx=4)
        self.b_muat = ttk.Button(h, text="Muat / Scan", style="Aksi.TButton", command=self.muat)
        self.b_muat.pack(side="left", padx=14)
        self.l_info = ttk.Label(h, text="", style="Kecil.TLabel")
        self.l_info.pack(side="left")
        t = ttk.Frame(f)
        t.pack(fill="both", expand=True, pady=6)
        self.tv = ttk.Treeview(t, columns=[k for k, *_ in self.KOL], show="headings", selectmode="browse")
        for k_, lb, w, a in self.KOL:
            self.tv.heading(k_, text=lb)
            self.tv.column(k_, width=w, anchor=a, stretch=k_ == "uraian")
        self.tv.tag_configure("baru", background="#FFF2CC")
        self.tv.tag_configure("ubah", background="#E2EFDA")
        self.tv.tag_configure("judul", font=("Segoe UI", 9, "bold"))
        sb = ttk.Scrollbar(t, orient="vertical", command=self.tv.yview)
        self.tv.configure(yscrollcommand=sb.set)
        self.tv.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")
        self.tv.bind("<Double-1>", self._ubah)
        e = ttk.Frame(f)
        e.pack(fill="x")
        ttk.Button(e, text="Ubah baris (klik 2x)", command=self._ubah).pack(side="left")
        ttk.Button(e, text="+ Item baru di bawah baris terpilih", command=self._tambah).pack(side="left", padx=6)
        ttk.Button(e, text="Hapus item baru", command=self._hapus).pack(side="left")
        self.l_tot = ttk.Label(e, text="", font=("Segoe UI", 9, "bold"), foreground="#1F3864")
        self.l_tot.pack(side="right")
        s_ = ttk.Frame(f)
        s_.pack(fill="x", pady=(8, 0))
        self.v_simpan = tk.StringVar(value=c.get("simpan", "sama"))
        ttk.Radiobutton(s_, text="Tambahkan sheet CCO ke file MC-0 (dicadangkan dulu)", value="sama",
                        variable=self.v_simpan).pack(side="left")
        ttk.Radiobutton(s_, text="File baru di folder:", value="baru", variable=self.v_simpan).pack(side="left",
                                                                                                padx=(14, 0))
        self.v_out = tk.StringVar(value=c.get("output", ""))
        ttk.Entry(s_, textvariable=self.v_out, width=32).pack(side="left", padx=4)
        ttk.Button(s_, text="Pilih…", command=lambda: app.pilih_folder(self.v_out, "Folder hasil")).pack(side="left")
        ttk.Button(s_, text="Generate", style="Aksi.TButton", command=self.generate).pack(side="right")
        s2 = ttk.Frame(f)
        s2.pack(fill="x", pady=(6, 0))
        self.v_resch = tk.BooleanVar(value=c.get("reschedule", True))
        ttk.Checkbutton(s2, text="Buat juga Time Schedule RE - SCHEDULE (sheet 'TS Add', dari volume CCO)",
                        variable=self.v_resch).pack(side="left")
        ttk.Label(s2, text="masa pemeliharaan (hari)").pack(side="left", padx=(14, 4))
        self.v_pml = tk.StringVar(value=str(c.get("pemeliharaan", 180)))
        ttk.Entry(s2, textvariable=self.v_pml, width=6).pack(side="left")

    def _pilih(self, var):
        p = filedialog.askopenfilename(parent=self, filetypes=[("Excel", "*.xlsx *.xlsm *.xls")])
        if p:
            var.set(os.path.normpath(p))

    def muat(self):
        path, add = self.v_file.get().strip(), self.v_add.get().strip()
        if not os.path.isfile(path):
            messagebox.showerror(self.title(), "Pilih file MC-0 dulu.", parent=self)
            return
        sheet_add, kel = None, None
        if add:
            if not os.path.isfile(add):
                messagebox.showerror(self.title(), "File RAB addendum tidak ditemukan.", parent=self)
                return
            import baca_rab as br
            try:
                daftar = br.daftar_sheet(add)[1]
            except BaseException as e_:  # noqa: BLE001
                messagebox.showerror(self.title(), str(e_), parent=self)
                return
            dlg = PilihSheet(self, os.path.basename(add), daftar, jenis="RAB addendum")
            if not dlg.hasil:
                return
            sheet_add, kel = dlg.hasil, getattr(dlg, "kelompok", None)
        self.b_muat.configure(state="disabled")
        self.l_info.configure(text="Membaca …")
        hasil = {}

        def kerja():
            try:
                mc = self.mc100.baca_mc0(path)
                rows = self.cco.baris_awal(mc)
                pesan = []
                if add:
                    import baca_rab as br
                    rab = br.baca(add, sheet=sheet_add, kelompok=kel, ikut_sembunyi=True)
                    self.cco.gabung_addendum(rows, rab, log=pesan.append)
                hasil.update(rows=rows, ppn=mc["ppn"], pesan=pesan, data=jd_data(path))
            except BaseException as e_:  # noqa: BLE001
                hasil["err"] = str(e_)
        th = threading.Thread(target=kerja, daemon=True)
        th.start()

        def tunggu():
            if th.is_alive():
                self.after(300, tunggu)
                return
            self.b_muat.configure(state="normal")
            if "err" in hasil:
                self.l_info.configure(text="Gagal — lihat pesan")
                messagebox.showerror(self.title(), hasil["err"], parent=self)
                return
            self.rows, self.ppn = hasil["rows"], hasil["ppn"]
            self.l_info.configure(text=" ".join(hasil["pesan"]) or "Volume CCO = MC-0; ubah di tabel (klik 2x).")
            self._isi()
        tunggu()

    def _isi(self):
        sel = self.tv.selection()
        self.tv.delete(*self.tv.get_children())
        fmt = lambda v, d=2: "" if v is None else f"{v:,.{d}f}"  # noqa: E731
        for i, r in enumerate(self.rows):
            item = r["jenis"] in ("item", "subitem")
            tag = ("baru",) if r.get("baru") else (("ubah",) if item and (r.get("vol1") != r.get("vol0") or
                                                                       r.get("harga1") != r.get("harga0")) else
                                                  (() if item else ("judul",)))
            ket = "item baru" if r.get("baru") else ("" if not item else (
                "tambah" if (r.get("vol1") or 0) > (r.get("vol0") or 0) else
                "kurang" if (r.get("vol1") or 0) < (r.get("vol0") or 0) else ""))
            self.tv.insert("", "end", iid=str(i), tags=tag, values=(
                r.get("no") or "", ("    - " if r["jenis"] == "subitem" else "") + (r.get("uraian") or ""),
                r.get("sat") or "", fmt(r.get("vol0")) if item else "", fmt(r.get("harga0"), 0) if item else "",
                fmt(r.get("vol1")) if item else "", fmt(r.get("harga1"), 0) if item else "", ket))
        for s_ in sel:
            if self.tv.exists(s_):
                self.tv.selection_set(s_)
                self.tv.see(s_)
        rk = self.cco.ringkas(self.rows)
        self.l_tot.configure(text=f"MC0 Rp {rk['mc0']:,.0f}  →  CCO Rp {rk['cco']:,.0f}   (tambah {rk['tambah']:,.0f};"
                                  f" kurang {rk['kurang']:,.0f}; {rk['baru']} item baru)")

    def _sel(self):
        s_ = self.tv.selection()
        return int(s_[0]) if s_ else None

    def _dialog(self, judul, r):
        """Dialog isian baris: uraian, satuan, volume CCO, harga CCO. Kembalikan dict atau None."""
        d = ui.Jendela(self)
        d.title(judul)
        d.transient(self)
        v = {k: tk.StringVar(value="" if r.get(k) is None else str(r.get(k))) for k in ("uraian", "sat", "vol1",
                                                                                          "harga1")}
        for i, (k, lb) in enumerate((("uraian", "Uraian"), ("sat", "Satuan"), ("vol1", "Volume CCO"),
                                     ("harga1", "Harga satuan CCO"))):
            ttk.Label(d, text=lb).grid(row=i, column=0, sticky="w", padx=8, pady=3)
            ttk.Entry(d, textvariable=v[k], width=50 if k == "uraian" else 18,
                      state="normal" if (r.get("baru") or k in ("vol1", "harga1")) else "readonly").grid(
                row=i, column=1, sticky="w", padx=8)
        hasil = {}

        def ok():
            try:
                for k in ("vol1", "harga1"):
                    hasil[k] = float(v[k].get().replace(",", ".")) if v[k].get().strip() else 0.0
            except ValueError:
                messagebox.showerror(judul, "Volume / harga harus angka (pakai titik untuk desimal).", parent=d)
                return
            hasil["uraian"], hasil["sat"] = v["uraian"].get().strip(), v["sat"].get().strip() or None
            d.destroy()
        ttk.Button(d, text="OK", style="Aksi.TButton", command=ok).grid(row=4, column=1, sticky="e", padx=8, pady=8)
        d.grab_set()
        d.wait_window()
        return hasil or None

    def _ubah(self, *_):
        i = self._sel()
        if i is None or self.rows[i]["jenis"] not in ("item", "subitem"):
            return
        h = self._dialog("Ubah baris CCO", self.rows[i])
        if h:
            self.rows[i].update(h if self.rows[i].get("baru") else {"vol1": h["vol1"], "harga1": h["harga1"]})
            self._isi()

    def _tambah(self):
        i = self._sel()
        if i is None:
            messagebox.showinfo(self.title(), "Pilih baris tempat item baru disisipkan (di bawahnya).", parent=self)
            return
        h = self._dialog("Item baru (hanya di CCO)", {"baru": True})
        if h and h.get("uraian"):
            jenis = "subitem" if self.rows[i]["jenis"] == "subitem" else "item"
            self.rows.insert(i + 1, dict(h, jenis=jenis, no="", vol0=None, harga0=None, baru=True))
            self.cco._nomori(self.rows)
            self._isi()
            self.tv.selection_set(str(i + 1))

    def _hapus(self):
        i = self._sel()
        if i is None or not self.rows[i].get("baru"):
            messagebox.showinfo(self.title(), "Hanya item baru yang bisa dihapus; item MC-0 cukup diberi volume CCO 0.",
                                parent=self)
            return
        del self.rows[i]
        self.cco._nomori(self.rows)
        self._isi()

    def generate(self):
        import jadwal as jd
        if not self.rows:
            messagebox.showerror(self.title(), "Klik Muat / Scan dulu.", parent=self)
            return
        mulai = jd.ke_tanggal(self.v_mulai.get().strip())
        if not mulai:
            messagebox.showerror(self.title(), "Isi tanggal addendum berlaku (dd/mm/yyyy).", parent=self)
            return
        path = self.v_file.get().strip()
        os.makedirs(DATA_APP, exist_ok=True)
        pj = os.path.join(DATA_APP, "baris_cco.json")
        with open(pj, "w", encoding="utf-8") as f_:
            json.dump(self.rows, f_, ensure_ascii=False, default=str)
        pd = os.path.join(DATA_APP, "data_lengkap.json")
        with open(pd, "w", encoding="utf-8") as f_:
            json.dump(self.app.cfg.get("lengkap", {}).get("data", {}), f_, ensure_ascii=False)
        gabung = self.v_simpan.get() == "sama"
        out = self.v_out.get().strip() or os.path.dirname(path)
        hasil = os.path.join(DATA_APP if gabung else out, nama_hasil(f"CCO {self.v_ke.get()}", out))
        self.app.cfg["cco"] = {"file": path, "addendum": self.v_add.get(), "mulai": self.v_mulai.get(),
                               "ke": self.v_ke.get(), "simpan": self.v_simpan.get(), "output": self.v_out.get(),
                               "reschedule": self.v_resch.get(), "pemeliharaan": self.v_pml.get().strip()}
        self.app._simpan()
        a = [os.path.join(HERE, "cco.py"), path, "--output", hasil, "--mulai", mulai.isoformat(), "--ke",
             self.v_ke.get().strip() or "I", "--baris", pj, "--data", pd] + arg_logo(self.app)
        if gabung:
            a += ["--gabung-ke", path]
            hasil = path
        if self.v_resch.get():
            a += ["--reschedule", "--pemeliharaan", self.v_pml.get().strip() or "180"]
        judul = self.title()
        self.destroy()
        self.app.jalankan(a, judul, hasil=hasil)


def jd_data(path):
    import jadwal as jd
    return jd.data_database(path)


class JendelaLengkap(ui.Jendela):
    """Laporan fisik lengkap dari template: proyek baru dari file RAB (tahap 1)."""
    FORM = (("Data kontrak", (("kegiatan", "Kegiatan"), ("subkegiatan", "Sub kegiatan"), ("pekerjaan", "Pekerjaan"),
                              ("lokasi", "Lokasi"), ("nospk", "No. SPK"), ("tglspk", "Tanggal SPK"),
                              ("nilaispk", "Nilai SPK (Rp)"), ("nospmk", "No. SPMK"), ("tglspmk", "Tanggal SPMK"),
                              ("waktu", "Waktu pelaksanaan (hari)"), ("tahun", "Tahun anggaran"),
                              ("pagu", "Pagu (Rp)"))),
            ("Penyedia & pengawas", (("kontraktor", "Kontraktor"), ("dirkontraktor", "Direktur kontraktor"),
                                     ("pelaksana", "Pelaksana"), ("k3", "Petugas K3"),
                                     ("konsultan", "Konsultan pengawas"), ("dirkonsultan", "Direktur konsultan"),
                                     ("teamleader", "Team leader"), ("inspector", "Inspector"))),
            ("Pejabat & kop OPD", (("ppk", "PPK"), ("nipppk", "NIP PPK"), ("pptk", "PPTK"), ("nippptk", "NIP PPTK"),
                                   ("opd1", "Jabatan OPD baris 1"), ("opd2", "Jabatan OPD baris 2"),
                                   ("opd3", "Jabatan OPD baris 3"), ("pemda", "Kop: pemerintah"),
                                   ("dinas1", "Kop: dinas baris 1"), ("dinas2", "Kop: dinas baris 2"),
                                   ("alamat", "Kop: alamat"))))

    BAGIAN_MC0 = ("database", "cover", "rab", "mc0")

    def __init__(self, app, folder_awal="", mode="lengkap"):
        super().__init__(app)
        import laporan_lengkap as ll
        self.app, self.ll, self.mode = app, ll, mode
        self.rab = None
        c = app.cfg.get("lengkap", {})
        self.title({"mc0": "Buat MC-0 (dari RAB)", "semua": "Buat Laporan Lengkap"}.get(mode, "Laporan fisik lengkap"))
        self.transient(app)
        # tinggi jendela menyesuaikan layar (laptop 768 px tidak terpotong)
        tinggi = max(520, min(760, self.winfo_screenheight() - 90))
        self.geometry(f"1000x{tinggi}")
        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=8, pady=8)
        t1, t2, t3_luar = ttk.Frame(nb, padding=10), ttk.Frame(nb, padding=10), ttk.Frame(nb, padding=10)
        nb.add(t1, text="1. File & scan RAB")
        nb.add(t2, text="2. Data kontrak")
        nb.add(t3_luar, text="3. Laporan & generate" if mode == "semua" else "3. Bagian & generate")
        # tab 3: tombol aksi selalu tampak di bawah, isian di atasnya bisa digulir
        self._bawah3 = ttk.Frame(t3_luar)
        self._bawah3.pack(side="bottom", fill="x", pady=(6, 0))
        t3 = ctk.CTkScrollableFrame(t3_luar, fg_color="transparent")
        t3.pack(fill="both", expand=True)
        # ---------- tab 1
        self.v_rab = tk.StringVar(value=c.get("rab", ""))
        self.v_ana = tk.StringVar(value=c.get("analisa", ""))
        self.v_dk = tk.StringVar(value=c.get("file_kontrak", ""))
        ff = ttk.Frame(t1)
        ff.pack(fill="x", pady=(8, 4))
        baris = (("File RAB", self.v_rab, "RAB kontraktor (boleh berisi sheet REKAP ANALISA & analisa)", True),
                 ("File analisa (opsional)", self.v_ana, "RAB PERENCANAAN (harga satuan ber-link ke sheet analisa) / "
                  "workbook AHSP Cipta Karya; item RAB dipasangkan ke analisanya. Kosong = AHSP SE 30/2025 bawaan",
                  True))
        for i, (lb, var, ket, aktif) in enumerate(baris):
            ttk.Label(ff, text=lb, width=22).grid(row=i * 2, column=0, sticky="w")
            ttk.Entry(ff, textvariable=var, state="normal" if aktif else "disabled").grid(row=i * 2, column=1,
                                                                                         sticky="ew", padx=6)
            ttk.Button(ff, text="Pilih…", state="normal" if aktif else "disabled",
                       command=lambda v=var: self._pilih(v)).grid(row=i * 2, column=2)
            ttk.Label(ff, text=ket, style="Kecil.TLabel").grid(row=i * 2 + 1, column=1, sticky="w", padx=6)
        ff.columnconfigure(1, weight=1)
        bb = ttk.Frame(t1)
        bb.pack(fill="x", pady=(6, 4))
        self.b_scan = ttk.Button(bb, text="Scan RAB", style="Aksi.TButton", command=self.scan)
        self.b_scan.pack(side="left")
        self.l_scan = ttk.Label(bb, text="Pilih file RAB lalu Scan: pilih sheet RAB, item tanpa analisa ditandai KUNING.")
        self.l_scan.pack(side="left", padx=10)
        ttk.Label(t1, text="Hasil scan bisa diubah sebelum dipakai ke template: klik 2x baris (no, uraian, satuan, "
                           "volume, harga satuan). Baris yang diubah ditandai biru; file RAB asli tidak diubah.",
                  style="Kecil.TLabel").pack(anchor="w", pady=(0, 4))
        kol = ("no", "uraian", "sat", "vol", "harga", "status", "ket")
        self.tv = ttk.Treeview(t1, columns=kol, show="headings", height=18)
        for k_, lb, w in (("no", "No", 60), ("uraian", "Uraian pekerjaan", 330), ("sat", "Sat", 45),
                          ("vol", "Volume", 70), ("harga", "Harga satuan", 95), ("status", "Analisa", 95),
                          ("ket", "Keterangan", 260)):
            self.tv.heading(k_, text=lb)
            self.tv.column(k_, width=w, anchor="e" if k_ in ("vol", "harga") else "w")
        self.tv.tag_configure("kuning", background="#FFF2CC")
        self.tv.tag_configure("judul", font=("Segoe UI", 9, "bold"))
        self.tv.tag_configure("diubah", background="#DDEBF7")
        self.tv.bind("<Double-1>", self._ubah_baris)
        self.tv.bind("<Return>", self._ubah_baris)
        self.ubah = {}  # {baris RAB: {no, uraian, sat, vol, harga}} isian yang diubah di tabel scan
        sb = ttk.Scrollbar(t1, orient="vertical", command=self.tv.yview)
        self.tv.configure(yscrollcommand=sb.set)
        self.tv.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")
        # ---------- tab 2
        self.v = {}
        simpan = c.get("data", {})
        fdk = ttk.Frame(t2)
        fdk.pack(fill="x", pady=(0, 8))
        ttk.Label(fdk, text="File data kontrak (opsional)").grid(row=0, column=0, sticky="w")
        ttk.Entry(fdk, textvariable=self.v_dk).grid(row=0, column=1, sticky="ew", padx=6)
        ttk.Button(fdk, text="Pilih…", command=self._pilih_kontrak).grid(row=0, column=2)
        ttk.Label(fdk, text="Excel berisi data kontrak (sheet Database laporan fisik atau daftar label : isi) — "
                            "isian di bawah terisi otomatis; tetap bisa diketik / dikoreksi.",
                  style="Kecil.TLabel").grid(row=1, column=1, sticky="w", padx=6)
        fdk.columnconfigure(1, weight=1)
        kanvas = ctk.CTkScrollableFrame(t2, fg_color="transparent", corner_radius=0)
        kanvas.pack(fill="both", expand=True)
        for j, (judul, isian) in enumerate(self.FORM):
            lf = ttk.LabelFrame(kanvas, text=judul, padding=6)
            lf.grid(row=0, column=j, sticky="nsew", padx=4)
            for i, (key, lb) in enumerate(isian):
                ttk.Label(lf, text=lb).grid(row=i * 2, column=0, sticky="w")
                self.v[key] = tk.StringVar(value=str(simpan.get(key, "") or ""))
                ttk.Entry(lf, textvariable=self.v[key], width=34).grid(row=i * 2 + 1, column=0, sticky="ew",
                                                                      pady=(0, 3))
            kanvas.columnconfigure(j, weight=1)
        fk = ttk.LabelFrame(kanvas, text="Kop untuk COVER (gambar dari PC)", padding=6)
        fk.grid(row=1, column=0, columnspan=len(self.FORM), sticky="ew", padx=4, pady=(8, 0))
        self.v_kop = {}
        for i, (key, lb, _) in enumerate(KOP):
            ttk.Label(fk, text=lb, width=16).grid(row=i, column=0, sticky="w")
            self.v_kop[key] = tk.StringVar(value=c.get(key, ""))
            ttk.Entry(fk, textvariable=self.v_kop[key]).grid(row=i, column=1, sticky="ew", padx=6, pady=2)
            ttk.Button(fk, text="Pilih…", command=lambda v=self.v_kop[key]: self._pilih(v, gambar=True)).grid(
                row=i, column=2, pady=2)
            ttk.Button(fk, text="Hapus", command=lambda v=self.v_kop[key]: v.set("")).grid(row=i, column=3,
                                                                                         padx=(4, 0), pady=2)
        fk.columnconfigure(1, weight=1)
        ttk.Label(kanvas, text="Kop kosong = cover memakai nama dari data kontrak (kontraktor / konsultan pengawas; "
                               "kop dinas dari isian Kop: pemerintah / dinas / alamat). Isian data kontrak yang "
                               "kosong dibiarkan kosong di laporan. Kegiatan/pekerjaan/lokasi terisi otomatis dari "
                               "kop RAB saat Scan.", style="Kecil.TLabel", wraplength=900, justify="left").grid(
            row=2, column=0, columnspan=len(self.FORM), sticky="w", padx=4, pady=(6, 0))
        # ---------- tab 3
        self.vb = {}
        if mode == "semua":
            self._tab3_semua(t3, c, folder_awal)
            self.sheet_rab, self.kelompok = "", None
            self.v_rab.trace_add("write", lambda *_: self._file_berubah())
            return
        if mode == "mc0":
            for key in self.BAGIAN_MC0:
                self.vb[key] = tk.BooleanVar(value=True)
            ttk.Label(t3, text="Dibuat: Database, COVER (sampul MC-0), RAB, MC-0",
                      font=("Segoe UI", 10, "bold"), foreground="#1F3864").pack(anchor="w")
        else:
            ttk.Label(t3, text="Bagian yang dibuat", font=("Segoe UI", 10, "bold"),
                      foreground="#1F3864").pack(anchor="w")
            fb = ttk.Frame(t3)
            fb.pack(fill="x", pady=4)
            pilih_lama = set(c.get("bagian", [k_ for k_, _, _, a in ll.BAGIAN if a]))
            for i, (key, lb, _, aktif) in enumerate(ll.BAGIAN):
                self.vb[key] = tk.BooleanVar(value=aktif and (key in pilih_lama or key in ll.WAJIB))
                ttk.Checkbutton(fb, text=lb + ("" if aktif else "  (tahap 2)"), variable=self.vb[key],
                                state="normal" if aktif and key not in ll.WAJIB else "disabled").grid(
                    row=i // 2, column=i % 2, sticky="w", padx=(0, 30), pady=1)
        self.v_kuning = tk.BooleanVar(value=c.get("kuning", True))
        ttk.Checkbutton(t3, text="Tandai KUNING item tanpa analisa di sheet RAB hasil", variable=self.v_kuning).pack(
            anchor="w", pady=(8, 0))
        ttk.Label(t3, text="Simpan hasil", font=("Segoe UI", 10, "bold"), foreground="#1F3864").pack(
            anchor="w", pady=(12, 0))
        self.v_simpan = tk.StringVar(value=c.get("simpan", "baru"))
        ttk.Radiobutton(t3, text="File baru (di folder di bawah)", value="baru", variable=self.v_simpan).pack(
            anchor="w")
        ttk.Radiobutton(t3, text="Tambahkan ke file RAB yang dipilih (sheet hasil disalin ke file itu; file "
                                 "dicadangkan dulu ke _cadangan)", value="sama", variable=self.v_simpan).pack(anchor="w")
        fo = ttk.Frame(t3)
        fo.pack(fill="x", pady=(6, 0))
        ttk.Label(fo, text="Folder file baru").pack(side="left")
        self.v_out = tk.StringVar(value=c.get("output", folder_awal))
        ttk.Entry(fo, textvariable=self.v_out, width=60).pack(side="left", padx=6)
        ttk.Button(fo, text="Pilih…", command=self._pilih_out).pack(side="left")
        ttk.Label(t3, text="Hasil: '<MC0 / Laporan Fisik> <nama folder hasil>.xlsx' (item tanpa analisa ditandai kuning). "
                           "Template diisi lewat Microsoft Excel (Windows) atau LibreOffice; rumus, grafik dan gambar "
                           "template tetap utuh. Proses ± 1 menit.", style="Kecil.TLabel", wraplength=900,
                  justify="left").pack(anchor="w", pady=(8, 0))
        ttk.Button(self._bawah3, text="Generate", style="Aksi.TButton", command=self.generate).pack(anchor="e")
        self.sheet_rab, self.kelompok = "", None
        self.v_rab.trace_add("write", lambda *_: self._file_berubah())

    # ------------------------------------------------------------ Laporan Lengkap (mode "semua")
    LANGKAH = (("mc0", "MC-0", "Database, COVER, RAB, MC-0 dari RAB (wajib, dasar semua laporan)"),
               ("kurva", "Kurva S", "Time schedule & kurva S, jadwal otomatis per tahap kerja"),
               ("mingguan", "Laporan Mingguan", "1 blok per minggu + sampul tiap minggu"),
               ("bulanan", "Laporan Bulanan", "rekap tiap 4 minggu + sampul tiap bulan"),
               ("harian", "Laporan Harian", "volume minggu dibagi ke hari kerja (tanpa sampul)"),
               ("cco", "CCO / Addendum", "dari RAB addendum; lalu TS Add & Mingguan Add otomatis"),
               ("realpel", "Realisasi Pelaksanaan", "kurva S rencana vs realisasi dari Laporan Mingguan"),
               ("mc100", "MC-100", "realisasi s/d minggu terakhir"))
    BUTUH = {"kurva": ("mc0",), "mingguan": ("kurva",), "bulanan": ("mingguan",), "harian": ("mingguan",),
             "cco": ("mc0",), "mc100": ("mingguan",), "realpel": ("mingguan",)}

    def _tab3_semua(self, t3, c, folder_awal):
        cs = self.app.cfg.get("laporan_lengkap", {})
        ttk.Label(t3, text="Laporan yang dibuat (berurutan ke SATU file)", font=("Segoe UI", 10, "bold"),
                  foreground="#1F3864").pack(anchor="w")
        fl = ttk.Frame(t3)
        fl.pack(fill="x", pady=(4, 0))
        self.v_langkah = {}
        pilih_lama = set(cs.get("langkah", ["mc0", "kurva", "mingguan", "bulanan"]))
        for i, (key, judul, ket) in enumerate(self.LANGKAH):
            self.v_langkah[key] = tk.BooleanVar(value=key == "mc0" or key in pilih_lama)
            ttk.Checkbutton(fl, text=judul, variable=self.v_langkah[key], state="disabled" if key == "mc0" else
                            "normal", command=lambda k_=key: self._langkah_berubah(k_)).grid(
                row=i, column=0, sticky="w", pady=1)
            ttk.Label(fl, text=ket, style="Kecil.TLabel").grid(row=i, column=1, sticky="w", padx=10)
        # pilihan tiap laporan
        fp = ttk.LabelFrame(t3, text="Pilihan", padding=8)
        fp.pack(fill="x", pady=(10, 0))
        self.v_pel = tk.StringVar(value=str(cs.get("pemeliharaan", 180)))
        self.v_isi_mg = tk.StringVar(value=cs.get("isi_mingguan", "draf"))
        self.v_mg_harian = tk.StringVar(value=cs.get("minggu_harian", "terakhir"))
        self.v_mg_mingguan = tk.StringVar(value=cs.get("minggu_mingguan", "semua"))
        self.v_bl_bulanan = tk.StringVar(value=cs.get("bulan_bulanan", "semua"))
        self.v_add = tk.StringVar(value=cs.get("addendum", ""))
        self.v_sheet_add = tk.StringVar(value=cs.get("sheet_add", ""))
        self.v_mulai_add = tk.StringVar(value=cs.get("mulai_add", ""))
        self.v_ke_add = tk.StringVar(value=cs.get("ke_add", "I"))
        r = 0
        ttk.Label(fp, text="Kurva S: masa pemeliharaan (hari)").grid(row=r, column=0, sticky="w")
        ttk.Spinbox(fp, from_=0, to=720, increment=30, textvariable=self.v_pel, width=8).grid(
            row=r, column=1, sticky="w", padx=6)
        r += 1
        ttk.Label(fp, text="Mingguan: isi 'dalam minggu ini'").grid(row=r, column=0, sticky="w", pady=2)
        fr = ttk.Frame(fp)
        fr.grid(row=r, column=1, columnspan=3, sticky="w", padx=6)
        ttk.Radiobutton(fr, text="draf dari rencana kurva S", value="draf", variable=self.v_isi_mg).pack(side="left")
        ttk.Radiobutton(fr, text="kosong (diisi manual)", value="kosong", variable=self.v_isi_mg).pack(
            side="left", padx=10)
        r += 1
        for lb, var in (("Mingguan: minggu ke-", self.v_mg_mingguan), ("Bulanan: bulan ke-", self.v_bl_bulanan)):
            ttk.Label(fp, text=lb).grid(row=r, column=0, sticky="w", pady=2)
            ttk.Combobox(fp, textvariable=var, values=["semua", "terakhir"], width=12).grid(
                row=r, column=1, sticky="w", padx=6)
            ttk.Label(fp, text="sampul & area cetak hanya periode ini (struktur semua minggu tetap dibuat)"
                      if "minggu" in lb else "sheet & sampul hanya bulan ini", style="Kecil.TLabel").grid(
                row=r, column=2, sticky="w")
            r += 1
        ttk.Label(fp, text="Harian: minggu ke-").grid(row=r, column=0, sticky="w", pady=2)
        ttk.Combobox(fp, textvariable=self.v_mg_harian, values=["terakhir", "semua"], width=12).grid(
            row=r, column=1, sticky="w", padx=6)
        ttk.Label(fp, text="mis. terakhir · semua · 3 · 1-4", style="Kecil.TLabel").grid(row=r, column=2,
                                                                                       sticky="w")
        r += 1
        ttk.Label(fp, text="CCO: file RAB addendum").grid(row=r, column=0, sticky="w", pady=(6, 2))
        ttk.Entry(fp, textvariable=self.v_add, width=50).grid(row=r, column=1, columnspan=2, sticky="ew", padx=6,
                                                             pady=(6, 2))
        ttk.Button(fp, text="Pilih…", command=lambda: self._pilih(self.v_add)).grid(row=r, column=3, pady=(6, 2))
        r += 1
        fa = ttk.Frame(fp)
        fa.grid(row=r, column=1, columnspan=3, sticky="w", padx=6)
        ttk.Label(fa, text="sheet").pack(side="left")
        ttk.Entry(fa, textvariable=self.v_sheet_add, width=14).pack(side="left", padx=(4, 12))
        ttk.Label(fa, text="tanggal mulai addendum (dd/mm/yyyy)").pack(side="left")
        ttk.Entry(fa, textvariable=self.v_mulai_add, width=12).pack(side="left", padx=(4, 12))
        ttk.Label(fa, text="addendum ke-").pack(side="left")
        ttk.Entry(fa, textvariable=self.v_ke_add, width=5).pack(side="left", padx=4)
        ttk.Label(fp, text="sheet kosong = dicari otomatis", style="Kecil.TLabel").grid(row=r + 1, column=1,
                                                                                    sticky="w", padx=6)
        fp.columnconfigure(2, weight=1)
        # simpan
        self.v_kuning = tk.BooleanVar(value=c.get("kuning", True))
        ttk.Checkbutton(t3, text="Tandai KUNING item tanpa analisa di sheet RAB hasil", variable=self.v_kuning).pack(
            anchor="w", pady=(8, 0))
        fo = ttk.Frame(t3)
        fo.pack(fill="x", pady=(8, 0))
        ttk.Label(fo, text="Folder hasil").pack(side="left")
        self.v_out = tk.StringVar(value=cs.get("output") or c.get("output", folder_awal))
        ttk.Entry(fo, textvariable=self.v_out, width=60).pack(side="left", padx=6)
        ttk.Button(fo, text="Pilih…", command=self._pilih_out).pack(side="left")
        ttk.Label(t3, text="Hasil: 'Laporan Fisik <nama folder hasil>.xlsx' berisi semua sheet yang dipilih (saling "
                           "link: RAB -> MC-0 -> TS -> Mingguan -> Bulanan; data kontrak dari Database) + sampul "
                           "tiap laporan di sheet COVER. Proses beberapa menit; bila satu langkah gagal, langkah "
                           "sebelumnya tetap tersimpan.", style="Kecil.TLabel", wraplength=900,
                  justify="left").pack(anchor="w", pady=(8, 0))
        ttk.Button(self._bawah3, text="Buat Laporan Lengkap  ▶", style="Aksi.TButton",
                   command=self.generate_semua).pack(anchor="e")

    def _langkah_berubah(self, key):
        """Centang laporan -> laporan yang dibutuhkannya ikut dicentang; hapus centang -> yang bergantung ikut lepas."""
        if self.v_langkah[key].get():
            for b in self.BUTUH.get(key, ()):
                if not self.v_langkah[b].get():
                    self.v_langkah[b].set(True)
                    self._langkah_berubah(b)
        else:
            for k_, butuh in self.BUTUH.items():
                if key in butuh and self.v_langkah[k_].get():
                    self.v_langkah[k_].set(False)
                    self._langkah_berubah(k_)

    def generate_semua(self):
        import jadwal as jd
        if not self.rab:
            messagebox.showerror(self.title(), "Scan RAB dulu (tab 1).", parent=self)
            return
        langkah = [k_ for k_, _, _ in self.LANGKAH if self.v_langkah[k_].get()]
        for var in (self.v_mg_mingguan, self.v_bl_bulanan, self.v_mg_harian):
            try:
                bl.pilih_periode(var.get().strip() or "semua", range(1, 60))
            except SystemExit as e:
                messagebox.showerror(self.title(), str(e), parent=self)
                return
        cco = {}
        if "cco" in langkah:
            mulai = jd.ke_tanggal(self.v_mulai_add.get().strip())
            if not (self.v_add.get().strip() and os.path.exists(self.v_add.get().strip()) and mulai):
                messagebox.showerror(self.title(), "CCO: pilih file RAB addendum dan isi tanggal mulai addendum "
                                     "(dd/mm/yyyy).", parent=self)
                return
            cco = {"addendum": self.v_add.get().strip(), "sheet_add": self.v_sheet_add.get().strip(),
                   "mulai": mulai.isoformat(), "ke": self.v_ke_add.get().strip() or "I"}
        out = self.v_out.get().strip() or os.path.dirname(self.v_rab.get().strip())
        data = {k: v.get().strip() for k, v in self.v.items()}
        # laporan lengkap (MC-0 + laporan lain) = 'Laporan Fisik <folder>'; hanya MC-0 = 'MC0 <folder>'
        hasil = os.path.join(out, nama_hasil("MC0" if langkah == ["mc0"] else "Laporan Fisik", out))
        if os.path.exists(hasil) and not messagebox.askyesno(
                self.title(), f"File sudah ada:\n{hasil}\n\nTimpa (dibuat ulang dari awal)?", parent=self):
            return
        os.makedirs(DATA_APP, exist_ok=True)
        pj = os.path.join(DATA_APP, "data_lengkap.json")
        with open(pj, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=1)
        kop = {k_: v.get().strip() for k_, v in self.v_kop.items()}
        libur = self.app.cfg.get("libur", [])
        rencana = {"output": hasil, "rab": self.v_rab.get().strip(), "sheet": self.rab["sheet"],
                   "kelompok": self.kelompok + 1 if self.kelompok is not None else 0,
                   "analisa": self.v_ana.get().strip(), "data": pj, "kop": arg_logo(self.app, kop),
                   "ubah": self._file_ubah(),
                   "tanpa_kuning": not self.v_kuning.get(), "langkah": langkah,
                   "pemeliharaan": self._angka(self.v_pel.get(), 180), "isi_mingguan": self.v_isi_mg.get(),
                   "minggu_mingguan": self.v_mg_mingguan.get().strip() or "semua",
                   "bulan_bulanan": self.v_bl_bulanan.get().strip() or "semua",
                   "cco": cco, "harian": {"minggu": self.v_mg_harian.get().strip() or "terakhir",
                                          "libur": "; ".join(f"{iso}={ket}" if ket else iso for iso, ket in libur),
                                          "ahsp": (self.v_ana.get().strip() or
                                                   self.app.cfg.get("generate", {}).get("ahsp", "")),
                                          "pdf": False}}
        pr = os.path.join(DATA_APP, "rencana_lengkap.json")
        with open(pr, "w", encoding="utf-8") as f:
            json.dump(rencana, f, ensure_ascii=False, indent=1)
        self.app.cfg["lengkap"] = dict(self.app.cfg.get("lengkap", {}), rab=self.v_rab.get().strip(),
                                       analisa=self.v_ana.get().strip(), data=data, kuning=self.v_kuning.get(),
                                       file_kontrak=self.v_dk.get().strip(), **kop)
        self.app.cfg["laporan_lengkap"] = {"langkah": langkah, "pemeliharaan": self.v_pel.get(),
                                           "isi_mingguan": self.v_isi_mg.get(),
                                           "minggu_harian": self.v_mg_harian.get(), "addendum": self.v_add.get(),
                                           "minggu_mingguan": self.v_mg_mingguan.get(),
                                           "bulan_bulanan": self.v_bl_bulanan.get(),
                                           "sheet_add": self.v_sheet_add.get(), "mulai_add": self.v_mulai_add.get(),
                                           "ke_add": self.v_ke_add.get(), "output": out}
        self.app._simpan()
        judul = self.title()
        self.destroy()
        self.app.jalankan([os.path.join(HERE, "laporan_berantai.py"), "--rencana", pr], judul, hasil=hasil)

    @staticmethod
    def _angka(v, cadangan):
        try:
            return int(float(str(v).strip()))
        except ValueError:
            return cadangan

    def _pilih_kontrak(self):
        p = filedialog.askopenfilename(parent=self, title="Pilih file Excel data kontrak",
                                       filetypes=[("Excel", "*.xlsx *.xlsm"), ("Semua", "*.*")])
        if not p:
            return
        p = os.path.normpath(p)
        self.v_dk.set(p)
        try:
            data = self.ll.baca_data_kontrak(p)
        except Exception as e:  # noqa: BLE001
            messagebox.showerror(self.title(), f"Tidak bisa membaca data kontrak:\n{e}", parent=self)
            return
        n = 0
        for key, v in data.items():
            if key in self.v and v not in (None, ""):
                self.v[key].set(self.ll.teks_kontrak(key, v))
                n += 1
        if n:
            messagebox.showinfo(self.title(), f"{n} isian data kontrak terisi dari file itu. Cek di tab 2. Data kontrak.",
                                parent=self)
        else:
            messagebox.showwarning(self.title(), "Tidak ada isian data kontrak yang dikenali di file itu "
                                   "(dicari label seperti PEKERJAAN, NO. SPK, PPK, …).", parent=self)

    def _pilih(self, var, gambar=False):
        ft = [("Gambar", "*.png *.jpg *.jpeg")] if gambar else [("Excel", "*.xlsx *.xlsm")]
        p = filedialog.askopenfilename(parent=self, filetypes=ft)
        if p:
            var.set(os.path.normpath(p))

    def _pilih_out(self):
        p = filedialog.askdirectory(parent=self)
        if p:
            self.v_out.set(os.path.normpath(p))

    def _file_berubah(self):
        self.rab, self.sheet_rab = None, ""
        self.tv.delete(*self.tv.get_children())
        self.l_scan.configure(text="Klik Scan: sheet di file dibaca, lalu pilih sheet RAB yang dipakai.")

    def scan(self):
        """Langkah 1: baca daftar sheet & deteksi tabel, lalu tanya sheet mana yang dipakai."""
        path = self.v_rab.get().strip()
        if not os.path.exists(path):
            messagebox.showerror("RAB", "Pilih file RAB dulu.", parent=self)
            return
        self.b_scan.configure(state="disabled")
        self.l_scan.configure(text="Memeriksa sheet di file …")
        hasil = {}

        def kerja():
            try:
                import baca_rab as br
                hasil["daftar"] = br.daftar_sheet(path)[1]
            except BaseException as e:  # noqa: BLE001
                hasil["err"] = str(e)
        th = threading.Thread(target=kerja, daemon=True)
        th.start()

        def tunggu():
            if th.is_alive():
                self.after(300, tunggu)
                return
            self.b_scan.configure(state="normal")
            if "err" in hasil:
                self.l_scan.configure(text="Gagal membaca file — lihat pesan.")
                messagebox.showerror("Scan RAB", hasil["err"], parent=self)
                return
            dlg = PilihSheet(self, os.path.basename(path), hasil["daftar"], self.sheet_rab)
            if not dlg.hasil:
                self.l_scan.configure(text="Scan dibatalkan: sheet RAB belum dipilih.")
                return
            self.kelompok = getattr(dlg, "kelompok", None)
            self._scan_sheet(path, dlg.hasil)
        tunggu()

    def _scan_sheet(self, path, sheet):
        """Langkah 2: baca sheet terpilih sebagai RAB (cek analisa → kuning)."""
        self.b_scan.configure(state="disabled")
        self.l_scan.configure(text=f"Membaca sheet '{sheet}' …")
        hasil = {}

        def kerja():
            try:
                import baca_rab as br
                import ahsp_ck as ck
                rab = br.baca(path, sheet=sheet, kelompok=self.kelompok, ikut_sembunyi=True)
                if not rab["ada_sheet_analisa"]:
                    ana = self.v_ana.get().strip()
                    data = ck.muat(ana) if ana and os.path.exists(ana) else ck.muat(
                        os.path.join(SKILL_DIR, "template", "ahsp_ck_2025.json"))
                    rab = br.baca(path, data, sheet=sheet, kelompok=self.kelompok, ikut_sembunyi=True)
                ana = self.v_ana.get().strip()
                if ana and os.path.exists(ana):  # file analisa = RAB perencanaan: item -> analisa aslinya
                    import analisa_sheet as an
                    an.hubungkan_perencanaan(rab, ana, log=lambda *_: None)
                hasil["rab"] = rab
            except BaseException as e:  # noqa: BLE001
                hasil["err"] = str(e)
        th = threading.Thread(target=kerja, daemon=True)
        th.start()

        def tunggu():
            if th.is_alive():
                self.after(300, tunggu)
                return
            self.b_scan.configure(state="normal")
            if "err" in hasil:
                self.l_scan.configure(text="Gagal membaca RAB — lihat pesan.")
                messagebox.showerror("Scan RAB", hasil["err"], parent=self)
                return
            self.sheet_rab = sheet
            self._tampil(hasil["rab"])
        tunggu()

    LABEL_STATUS = {"analisa": "ada", "ahsp": "AHSP bawaan", "tanpa": "BELUM ADA", "rusak": "RUSAK"}

    def _nilai_baris(self, b):
        return (b["no"], ("    - " if b["jenis"] == "subitem" else "") + b["uraian"], b["sat"],
                "" if b["vol"] is None else f"{b['vol']:,.2f}", "" if b["harga"] is None else f"{b['harga']:,.2f}",
                self.LABEL_STATUS.get(b["status"], ""), b["ket"])

    def _tag_baris(self, b):
        import baca_rab as br
        if b.get("r") in self.ubah:
            return ("diubah",)
        return ("kuning",) if br.perlu_peringatan(b) else (("judul",) if b["jenis"] in ("grup", "subgrup") else ())

    def _tampil(self, rab):
        import baca_rab as br
        self.rab = rab
        self.ubah = {}
        self.tv.delete(*self.tv.get_children())
        label = self.LABEL_STATUS
        for i, b in enumerate(rab["baris"]):
            self.tv.insert("", "end", iid=str(i), tags=self._tag_baris(b), values=self._nilai_baris(b))
        n, hit, kuning = br.ringkas(rab)
        self.l_scan.configure(text=f"Sheet '{rab['sheet']}': {n} item — " + ", ".join(
            f"{label.get(k, k)} {v}" for k, v in sorted(hit.items())) + f"; KUNING {len(kuning)} item"
            + (lambda n_: f"; {n_} baris di-hide ikut (tetap tersembunyi di MC-0)" if n_ else "")(
                sum(1 for b in rab["baris"] if b.get("sembunyi"))))
        for key in ("kegiatan", "subkegiatan", "pekerjaan", "lokasi", "tahun", "kontraktor"):
            if rab["info"].get(key) and not self.v[key].get().strip():
                self.v[key].set(rab["info"][key])
        if kuning:
            messagebox.showwarning("Scan RAB", f"{len(kuning)} item belum punya analisa / rujukan analisa rusak / "
                                   "jumlah harga tidak sesuai (baris KUNING). Generate tetap bisa dilanjutkan.",
                                   parent=self)

    def _ubah_baris(self, *_):
        """Ubah no / uraian / satuan / volume / harga satuan satu baris hasil scan (dipakai saat generate)."""
        sel = self.tv.selection()
        if not (sel and self.rab):
            return
        i = int(sel[0])
        b = self.rab["baris"][i]
        if not b.get("r"):
            return
        item = b["jenis"] in ("item", "subitem")
        d = ui.Jendela(self)
        d.title("Ubah baris RAB")
        d.transient(self)
        f = ttk.Frame(d, padding=12)
        f.pack(fill="both", expand=True)
        ttk.Label(f, text=f"Baris {b['r']} di sheet '{self.rab['sheet']}' ({b['jenis']})",
                  style="Kecil.TLabel").grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 6))
        isian = [("no", "No", b["no"]), ("uraian", "Uraian pekerjaan", b["uraian"])]
        if item:
            isian += [("sat", "Satuan", b["sat"]), ("vol", "Volume", "" if b["vol"] is None else f"{b['vol']:.10g}"),
                      ("harga", "Harga satuan", "" if b["harga"] is None else f"{b['harga']:.10g}")]
        v = {}
        for j, (k_, lb, nilai) in enumerate(isian, 1):
            ttk.Label(f, text=lb, width=16).grid(row=j, column=0, sticky="w", pady=2)
            v[k_] = tk.StringVar(value=str(nilai or ""))
            ttk.Entry(f, textvariable=v[k_], width=70 if k_ == "uraian" else 24).grid(row=j, column=1, sticky="w",
                                                                                       pady=2)

        def angka(t):
            t = t.strip().replace(" ", "")
            if not t:
                return None
            if "," in t and "." in t:  # 1.234,56 atau 1,234.56
                t = t.replace(".", "").replace(",", ".") if t.rfind(",") > t.rfind(".") else t.replace(",", "")
            elif "," in t:
                t = t.replace(",", ".")
            return float(t)

        def simpan():
            baru = {"no": v["no"].get().strip(), "uraian": " ".join(v["uraian"].get().split())}
            if item:
                try:
                    baru.update(sat=v["sat"].get().strip(), vol=angka(v["vol"].get()), harga=angka(v["harga"].get()))
                except ValueError:
                    messagebox.showerror("Ubah baris RAB", "Volume / harga satuan harus angka.", parent=d)
                    return
            if not baru["uraian"]:
                messagebox.showerror("Ubah baris RAB", "Uraian tidak boleh kosong.", parent=d)
                return
            b.update(baru)
            if item and b.get("vol") is not None and b.get("harga") is not None:
                b["jumlah"] = b["vol"] * b["harga"]
            self.ubah[b["r"]] = dict(self.ubah.get(b["r"], {}), **baru)
            self.tv.item(sel[0], values=self._nilai_baris(b), tags=self._tag_baris(b))
            d.destroy()
        bb = ttk.Frame(f)
        bb.grid(row=len(isian) + 1, column=0, columnspan=2, sticky="e", pady=(10, 0))
        ttk.Button(bb, text="Batal", command=d.destroy).pack(side="right")
        ttk.Button(bb, text="Simpan", style="Aksi.TButton", command=simpan).pack(side="right", padx=6)
        d.bind("<Return>", lambda e: simpan())

    def _file_ubah(self):
        """JSON isian yang diubah di tabel scan (untuk --ubah laporan_lengkap), atau '' bila tidak ada."""
        if not self.ubah:
            return ""
        os.makedirs(DATA_APP, exist_ok=True)
        p = os.path.join(DATA_APP, "rab_diubah.json")
        with open(p, "w", encoding="utf-8") as f_:
            json.dump({str(r): x for r, x in self.ubah.items()}, f_, ensure_ascii=False, indent=1)
        return p

    def generate(self):
        if not self.rab:
            messagebox.showerror("Laporan lengkap", "Scan RAB dulu (tab 1).", parent=self)
            return
        out = self.v_out.get().strip() or os.path.dirname(self.v_rab.get().strip())
        data = {k: v.get().strip() for k, v in self.v.items()}
        awalan = "MC0" if self.mode == "mc0" else "Laporan Fisik"
        gabung = self.v_simpan.get() == "sama"
        hasil = os.path.join(DATA_APP if gabung else out, nama_hasil(awalan, out))
        os.makedirs(DATA_APP, exist_ok=True)
        pj = os.path.join(DATA_APP, "data_lengkap.json")
        with open(pj, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=1)
        bagian = [k for k, v in self.vb.items() if v.get()]
        self.app.cfg["lengkap"] = {"rab": self.v_rab.get().strip(), "analisa": self.v_ana.get().strip(),
                                   "data": data, "bagian": bagian, "kuning": self.v_kuning.get(), "output": out,
                                   **{k_: v.get().strip() for k_, v in self.v_kop.items()},
                                   "simpan": self.v_simpan.get(),
                                   "file_kontrak": self.v_dk.get().strip()}
        self.app._simpan()
        a = [os.path.join(HERE, "laporan_lengkap.py"), "--rab", self.v_rab.get().strip(), "--output", hasil,
             "--data", pj, "--bagian", ",".join(bagian), "--sheet", self.rab["sheet"]]
        if self.kelompok is not None:
            a += ["--kelompok", str(self.kelompok + 1)]
        if self.v_ana.get().strip():
            a += ["--analisa", self.v_ana.get().strip()]
        if self._file_ubah():
            a += ["--ubah", self._file_ubah()]
        a += arg_logo(self.app, {k_: v.get().strip() for k_, v in self.v_kop.items()})
        if not self.v_kuning.get():
            a.append("--tanpa-kuning")
        if gabung:
            a += ["--gabung-ke", self.v_rab.get().strip()]
            hasil = self.v_rab.get().strip()
        judul = self.title()  # ambil sebelum jendela ditutup
        self.destroy()
        self.app.jalankan(a, judul, hasil=hasil)


class JendelaMasukan(ui.Jendela):
    """Pilih file masukan + cara simpan, lalu generate (mingguan/bulanan/MC-100) atau lanjut ke dialog harian."""
    # jenis -> (judul, keterangan, [kelompok awalan nama sheet yang WAJIB ada (salah satu per kelompok)])
    INFO = {"harian": ("Buat Laporan Harian", "File laporan fisik yang berisi sheet Laporan Mingguan",
                       [("MINGGUAN",)]),
            "mingguan": ("Buat Laporan Mingguan", "File yang berisi sheet TS (hasil Buat Kurva S; biasanya file "
                         "MC-0 yang sudah ditambah Kurva S)", [("TS", "TIME SCHEDULE", "KURVA S")]),
            "bulanan": ("Buat Laporan Bulanan", "File yang berisi sheet Mingguan (rekap tiap 4 minggu: bulan I = "
                        "minggu 1-4, II = 5-8, ... sampai selesai)", [("MINGGUAN",)]),
            "mc100": ("Buat MC-100", "File yang berisi sheet MC-0 (MC O) dan Mingguan (volume MC-100 = realisasi "
                      "s/d minggu terakhir)", [("MC O", "MC-0", "MC 0", "MC0", "MC.O"), ("MINGGUAN",)]),
            "realpel": ("Buat Realisasi Pelaksanaan", "File yang berisi sheet TS (Kurva S) dan Laporan Mingguan "
                        "(realisasi kumulatif tiap minggu)", [("TS", "TIME SCHEDULE", "KURVA S"), ("MINGGUAN",)])}
    SKRIP = {"mingguan": ("mingguan.py", "Mingguan"), "bulanan": ("bulanan.py", "Bulanan"),
             "mc100": ("mc100.py", "MC100"), "realpel": ("realisasi.py", "Real Pel")}

    def __init__(self, app, jenis):
        super().__init__(app)
        self.app, self.jenis = app, jenis
        judul, ket, self.butuh = self.INFO[jenis]
        c = app.cfg.get("masukan_" + jenis, {})
        self.title(judul)
        self.transient(app)
        f = ttk.Frame(self, padding=12)
        f.pack(fill="both", expand=True)
        ttk.Label(f, text=ket, font=("Segoe UI", 10, "bold"), foreground="#1F3864").grid(row=0, column=0,
                                                                                          columnspan=3, sticky="w")
        self.v_file = tk.StringVar(value=c.get("file", ""))
        ttk.Entry(f, textvariable=self.v_file, width=70).grid(row=1, column=0, columnspan=2, sticky="ew", pady=4)
        ttk.Button(f, text="Pilih…", command=self._pilih).grid(row=1, column=2, padx=4)
        self.l_cek = ttk.Label(f, text="", style="Kecil.TLabel")
        self.l_cek.grid(row=2, column=0, columnspan=3, sticky="w")
        ttk.Label(f, text="Simpan hasil", font=("Segoe UI", 10, "bold"), foreground="#1F3864").grid(
            row=3, column=0, sticky="w", pady=(10, 0))
        self.v_simpan = tk.StringVar(value=c.get("simpan", "baru"))
        ttk.Radiobutton(f, text="File baru di folder:", value="baru", variable=self.v_simpan).grid(
            row=4, column=0, sticky="w")
        self.v_out = tk.StringVar(value=c.get("output", ""))
        ttk.Entry(f, textvariable=self.v_out, width=50).grid(row=4, column=1, sticky="ew")
        ttk.Button(f, text="Pilih…", command=lambda: app.pilih_folder(self.v_out, "Folder hasil")).grid(
            row=4, column=2, padx=4)
        ttk.Label(f, text="kosong = folder LAPORAN FISIK di sebelah file masukan", style="Kecil.TLabel").grid(
            row=5, column=1, sticky="w")
        ttk.Radiobutton(f, text="Tambahkan ke file masukan (sheet hasil disalin ke file itu; dicadangkan dulu ke "
                                "_cadangan)", value="sama", variable=self.v_simpan).grid(row=6, column=0,
                                                                                         columnspan=3, sticky="w")
        self.v_isi = tk.StringVar(value=c.get("isi", "draf"))
        self.v_add = tk.BooleanVar(value=False)
        if jenis == "mingguan":
            self.c_add = ttk.Checkbutton(f, text="Mingguan Add: sejak addendum (dasar TS Add / CCO; s/d lalu dari "
                                                 "sheet Mingguan)", variable=self.v_add)
            self.c_add.grid(row=8, column=0, columnspan=3, sticky="w", pady=(10, 0))
            self.l_add = ttk.Label(f, text="", style="Kecil.TLabel")
            self.l_add.grid(row=9, column=0, columnspan=3, sticky="w", padx=(24, 0))
            self.ada_add = False
            fo = ttk.LabelFrame(f, text="Kolom 'Dalam Minggu Ini' (volume dikerjakan)", padding=6)
            fo.grid(row=7, column=0, columnspan=3, sticky="ew", pady=(10, 0))
            ttk.Radiobutton(fo, text="Draf dari rencana kurva S (koreksi sesuai lapangan di Excel)", value="draf",
                            variable=self.v_isi).pack(anchor="w")
            ttk.Radiobutton(fo, text="Kosong (diisi sendiri tiap minggu di Excel)", value="kosong",
                            variable=self.v_isi).pack(anchor="w")
        self.v_periode = tk.StringVar(value=c.get("periode", "semua"))
        if jenis in ("mingguan", "bulanan"):
            fpr = ttk.Frame(f)
            fpr.grid(row=10, column=0, columnspan=3, sticky="ew", pady=(10, 0))
            ttk.Label(fpr, text="Minggu ke-" if jenis == "mingguan" else "Bulan ke-",
                      font=("Segoe UI", 10, "bold")).pack(side="left")
            ttk.Combobox(fpr, textvariable=self.v_periode, values=["semua", "terakhir"], width=12).pack(
                side="left", padx=8)
            ttk.Label(fpr, text=("mis. 5 · 3-5 · 1,3,5 · terakhir · semua — " +
                                 ("ke file yang sama: hanya blok minggu itu (+ sampulnya) yang diperbarui, blok minggu "
                                  "lain & isian realisasinya tetap" if jenis == "mingguan" else
                                  "ke file yang sama: hanya sheet bulan itu (+ sampulnya) yang dibuat / diganti")),
                      style="Kecil.TLabel", wraplength=520, justify="left").pack(side="left")
        ttk.Button(f, text="Generate  ▶" if jenis in self.SKRIP else "Lanjut  ▶", style="Aksi.TButton",
                   command=self.lanjut).grid(row=11, column=2, sticky="e", pady=(14, 0))
        f.columnconfigure(1, weight=1)
        self.v_file.trace_add("write", lambda *_: self.after_idle(self._cek))
        self._cek()

    def _pilih(self):
        p = filedialog.askopenfilename(parent=self, filetypes=[("Excel", "*.xlsx *.xlsm")])
        if p:
            self.v_file.set(os.path.normpath(p))

    def _cek(self):
        p = self.v_file.get().strip()
        self.ok = False
        if not p or not os.path.isfile(p):
            self.l_cek.configure(text="pilih file .xlsx")
            return
        try:
            import openpyxl
            nama = openpyxl.load_workbook(p, read_only=True).sheetnames
        except Exception as e:  # noqa: BLE001
            self.l_cek.configure(text=f"⚠ tidak bisa dibaca: {e}")
            return
        ada, kurang = [], []
        for kel in self.butuh:
            cocok = [n for n in nama if n.strip().upper() == kel[0] or n.strip().upper().startswith(kel)]
            (ada if cocok else kurang).append(cocok[0] if cocok else kel[0])
        if self.jenis == "mingguan" and hasattr(self, "c_add"):  # centang selalu aktif; keterangan status saja
            self.ada_add = any(n.strip().upper() in ("TS ADD", "SC ADD") for n in nama)
            self.l_add.configure(text="✓ sheet TS Add (RE - SCHEDULE) ada di file ini" if self.ada_add else
                                 "file ini belum punya sheet TS Add: buat dulu lewat menu CCO / Addendum "
                                 "(sekalian membuat RE - SCHEDULE)")
        if not kurang:
            self.ok = True
            self.l_cek.configure(text="✓ ditemukan sheet: " + ", ".join(ada))
        else:
            self.l_cek.configure(text="⚠ sheet " + " & ".join(kurang) + " tidak ada di file ini")

    def lanjut(self):
        if not self.ok:
            messagebox.showerror(self.title(), "File masukan belum sesuai (lihat keterangan).", parent=self)
            return
        if self.jenis == "mingguan" and self.v_add.get() and not getattr(self, "ada_add", False):
            messagebox.showerror(self.title(), "Mingguan Add butuh sheet TS Add (RE - SCHEDULE) di file ini.\n\n"
                                 "Buat dulu lewat menu CCO / Addendum (centang 'Buat juga Time Schedule RE - "
                                 "SCHEDULE'), lalu buat Mingguan Add.", parent=self)
            return
        p = self.v_file.get().strip()
        out = self.v_out.get().strip() or os.path.join(os.path.dirname(p), "LAPORAN FISIK")
        periode = self.v_periode.get().strip() or "semua"
        if self.jenis in ("mingguan", "bulanan"):
            try:
                bl.pilih_periode(periode, range(1, 60))
            except SystemExit as e:
                messagebox.showerror(self.title(), str(e), parent=self)
                return
        self.app.cfg["masukan_" + self.jenis] = {"file": p, "simpan": self.v_simpan.get(), "output": self.v_out.get(),
                                                 "isi": self.v_isi.get(), "periode": periode}
        self.app._simpan()
        if self.jenis in self.SKRIP:
            skrip, awalan = self.SKRIP[self.jenis]
            gabung = self.v_simpan.get() == "sama"
            hasil = os.path.join(DATA_APP if gabung else out, nama_hasil(awalan, out))
            os.makedirs(os.path.dirname(hasil), exist_ok=True)
            pj = os.path.join(DATA_APP, "data_lengkap.json")
            os.makedirs(DATA_APP, exist_ok=True)
            with open(pj, "w", encoding="utf-8") as f_:
                json.dump(self.app.cfg.get("lengkap", {}).get("data", {}), f_, ensure_ascii=False)
            a = [os.path.join(HERE, skrip), p, "--output", hasil, "--data", pj] + arg_logo(self.app)
            if self.jenis in ("mingguan", "bulanan"):
                a += ["--minggu" if self.jenis == "mingguan" else "--bulan", periode]
            if self.jenis == "mingguan":
                a += ["--isi", self.v_isi.get()]
                if self.v_add.get():
                    a.append("--add")
                    hasil = os.path.join(os.path.dirname(hasil), nama_hasil("Mingguan Add", out))
                    a[a.index("--output") + 1] = hasil
            if gabung:
                a += ["--gabung-ke", p]
                hasil = p
            judul = self.title()
            self.destroy()
            self.app.jalankan(a, judul, hasil=hasil)
            return
        a = [os.path.join(HERE, "laporan_fisik.py"), p, "--output", out]
        if self.v_simpan.get() == "sama":
            a.append("--gabung-ke")
        self.destroy()
        if self.jenis == "harian":
            JendelaGenerate(self.app, a)


class JendelaFoto(ui.Jendela):
    """Foto dokumentasi per minggu untuk satu file laporan fisik. Empat SLOT dengan susunan sama seperti di laporan
    (1 kiri atas, 2 kanan atas, 3 kiri bawah, 4 kanan bawah); tiap slot diisi / diganti / dihapus satu per satu
    lewat kotaknya.
    Foto TIDAK disalin: proyek aktif hanya mencatat path foto pilihan per minggu & slot (proyek.json 'gambar'),
    dibaca laporan mingguan, bulanan & PPT. Foto versi lama di 'FOTO - <nama file>/dokumentasi' tetap terbaca
    sampai minggu itu diatur di sini. Menghapus slot hanya melepas rujukan; file foto tidak dihapus."""
    MAKS = 4
    POSISI = {1: "kiri atas", 2: "kanan atas", 3: "kiri bawah", 4: "kanan bawah"}
    UKURAN = (300, 190)

    def __init__(self, app, path, label, minggu_awal=None, saat_ubah=None, parent=None):
        super().__init__(parent or app)
        import jadwal as jd
        self.app, self.path, self.saat_ubah = app, path, saat_ubah
        self.base = bl.folder_paket(app.dir_proyek, path)
        self.lama = bl.folder_foto_file(path)
        self.title(f"Foto dokumentasi per minggu — {label}")
        self.transient(parent or app)
        self.geometry("1040x620")
        try:
            self.minggu = jd.baca_mingguan(path)["minggu"]  # [(no, mulai, akhir, kolom)]
        except BaseException:  # noqa: BLE001
            self.minggu = []
        f = ttk.Frame(self, padding=10)
        f.pack(fill="both", expand=True)
        kiri = ttk.Frame(f)
        kiri.pack(side="left", fill="y")
        self.tv = ttk.Treeview(kiri, columns=("mg", "periode", "foto"), show="headings", height=16,
                               selectmode="browse")
        for c, judul, w in (("mg", "Minggu", 70), ("periode", "Periode", 170), ("foto", "Foto", 60)):
            self.tv.heading(c, text=judul)
            self.tv.column(c, width=w, anchor="center" if c != "periode" else "w")
        self.tv.pack(fill="y", expand=True)
        self.tv.bind("<<TreeviewSelect>>", lambda e: self._tampil())
        kanan = ttk.Frame(f)
        kanan.pack(side="left", fill="both", expand=True, padx=(12, 0))
        self.lbl = ttk.Label(kanan, text="Pilih minggu di kiri.", style="Kecil.TLabel")
        self.lbl.pack(anchor="w", pady=(0, 4))
        ttk.Label(kanan, text="Susunan sama seperti di laporan. Klik kotak untuk memilih / mengganti foto slot itu.",
                  style="Kecil.TLabel").pack(anchor="w")
        self.grid_foto = ttk.Frame(kanan)
        self.grid_foto.pack(fill="both", expand=True, pady=(6, 0))
        self._gambar = []
        self._isi()
        if minggu_awal and self.tv.exists(str(minggu_awal)):
            self.tv.selection_set(str(minggu_awal))
            self.tv.see(str(minggu_awal))

    def _berubah(self):
        self.app._simpan()
        self.app._muat_paket()
        if self.saat_ubah:
            self.saat_ubah()

    def _k(self):
        sel = self.tv.selection()
        return int(sel[0]) if sel else None

    def _slot(self, k):
        return bl.foto_slot([self.base, self.lama], k)

    def _atur(self, k):
        """Rujukan foto minggu k di proyek {'slot': path}; pertama kali diisi dari susunan yang tampak sekarang."""
        foto = self.app._gambar_paket(self.path).setdefault("foto", {})
        if str(k) not in foto:
            foto[str(k)] = {str(j): q for j, q in self._slot(k).items()}
        return foto[str(k)]

    def _isi(self):
        pilih = self._k()
        self.tv.delete(*self.tv.get_children())
        for no, a, b, _ in self.minggu:
            per = (f"{a:%d/%m} – {b:%d/%m/%Y}" if a and b else "")
            n = len(self._slot(no))
            self.tv.insert("", "end", iid=str(no), values=(bl.ROMAWI[no] if no < len(bl.ROMAWI) else no, per,
                                                            f"{n}/4" if n else "—"))
        if pilih and self.tv.exists(str(pilih)):
            self.tv.selection_set(str(pilih))
        elif self.minggu:
            self.tv.selection_set(str(self.minggu[0][0]))

    def _tampil(self):
        for w in self.grid_foto.winfo_children():
            w.destroy()
        self._gambar = []
        k = self._k()
        if not k:
            return
        slot = self._slot(k)
        self.lbl.configure(text=f"Minggu ke-{bl.ROMAWI[k]}: {len(slot)} dari 4 slot terisi (foto dipakai dari tempatnya, tidak disalin)")
        W, H = self.UKURAN
        for i in range(1, self.MAKS + 1):
            sel = ttk.Frame(self.grid_foto)
            sel.grid(row=(i - 1) // 2, column=(i - 1) % 2, padx=6, pady=6, sticky="nw")
            p = slot.get(i)
            kotak = None
            if p:
                try:
                    im = Image.open(p)
                    im.thumbnail((W, H))
                    ph = ImageTk.PhotoImage(im)
                    self._gambar.append(ph)
                    kotak = tk.Label(sel, image=ph, bd=1, relief="solid", cursor="hand2")
                except Exception:  # noqa: BLE001
                    kotak = tk.Label(sel, text="(tidak bisa ditampilkan)", bd=1, relief="solid", cursor="hand2")
            if kotak is None:  # placeholder slot kosong
                kotak = tk.Label(sel, text=f"FOTO {i}\n({self.POSISI[i]})\n\nKlik untuk memilih foto", bd=2,
                                 relief="groove", fg="#7A7A7A", bg="#F3F4F6", cursor="hand2",
                                 width=W // 8, height=H // 17)
            kotak.pack()
            kotak.bind("<Button-1>", lambda e, i=i: self._pilih_slot(i))
            bar = ttk.Frame(sel)
            bar.pack(fill="x")
            ttk.Label(bar, text=f"{i}. {self.POSISI[i]}" + (f" — {os.path.basename(p)}" if p else ""),
                      style="Kecil.TLabel").pack(side="left")
            if p:
                ttk.Button(bar, text="Hapus", width=7, command=lambda i=i: self._hapus_slot(i)).pack(side="right")
            ttk.Button(bar, text="Ganti…" if p else "Pilih…", width=7,
                       command=lambda i=i: self._pilih_slot(i)).pack(side="right", padx=(0, 4))

    def _pilih_slot(self, i):
        k = self._k()
        if not k:
            return
        p = filedialog.askopenfilename(parent=self, title=f"Foto {i} ({self.POSISI[i]}) minggu ke-{bl.ROMAWI[k]}",
                                       filetypes=[("Gambar", "*.jpg *.jpeg *.png *.bmp")])
        if not p:
            return
        self._atur(k)[str(i)] = os.path.normpath(p)
        self.app._rujukan()
        self._isi()
        self._tampil()
        self._berubah()

    def _hapus_slot(self, i):
        k = self._k()
        if k and messagebox.askyesno(self.title(), f"Lepas foto {i} ({self.POSISI[i]}) dari minggu ke-"
                                     f"{bl.ROMAWI[k]}?\n(File fotonya tidak dihapus.)", parent=self):
            self._atur(k).pop(str(i), None)
            self.app._rujukan()
            self._isi()
            self._tampil()
            self._berubah()


class JendelaCetak(ui.Jendela):
    def __init__(self, app, arg):
        import laporan_fisik as lf
        super().__init__(app)
        self.app, self.arg = app, arg
        self.title("Cetak laporan fisik ke PDF")
        self.transient(app)
        f = ttk.Frame(self, padding=12)
        f.pack(fill="both", expand=True)
        ttk.Label(f, text="Bagian yang dicetak (satu PDF per paket, urut sesuai daftar):").pack(anchor="w")
        terakhir = set(app.cfg.get("cetak_fisik", ["cover", "kurva", "mingguan"]))
        self.v = {}
        for k, judul, _ in lf.BAGIAN_CETAK:
            self.v[k] = tk.BooleanVar(value=k in terakhir)
            ttk.Checkbutton(f, text=judul, variable=self.v[k]).pack(anchor="w")
        bar = ttk.Frame(f)
        bar.pack(fill="x", pady=(10, 0))
        ttk.Label(bar, text="Minggu (untuk laporan mingguan):").pack(side="left")
        self.v_mg = tk.StringVar(value=app.cfg.get("cetak_minggu", "terakhir"))
        ttk.Combobox(bar, textvariable=self.v_mg, values=["terakhir", "semua"], width=12).pack(side="left", padx=6)
        ttk.Label(f, text="Tulis 7 · 5-7 · 1,3,5 · terakhir · semua. File laporan fisik tidak diubah.",
                  style="Kecil.TLabel").pack(anchor="w")
        ttk.Button(f, text="Cetak PDF", style="Aksi.TButton", command=self.cetak).pack(anchor="e", pady=(12, 0))

    def cetak(self):
        bagian = [k for k, v in self.v.items() if v.get()]
        if not bagian:
            messagebox.showerror("Cetak", "Pilih minimal satu bagian.", parent=self)
            return
        self.app.cfg["cetak_fisik"], self.app.cfg["cetak_minggu"] = bagian, self.v_mg.get().strip()
        a = self.arg + ["--cetak", ",".join(bagian)]
        if "mingguan" in bagian:
            a += ["--minggu", self.v_mg.get().strip() or "terakhir"]
        self.destroy()
        self.app.jalankan(a, "Cetak laporan fisik")


def buka(path):
    if not path or not os.path.exists(path):
        messagebox.showwarning("Tidak ada", f"Belum ada:\n{path}")
        return
    if IS_WIN:
        os.startfile(path)  # noqa: S606
    else:
        subprocess.Popen(["xdg-open", path])


def paket_di(folder):
    """Daftar paket + kelengkapan file dari folder laporan fisik (aturan sama dengan script)."""
    if not folder or not os.path.isdir(folder):
        return []
    proyek, base = bl.lokasi_data(folder)
    try:
        daftar = bl.cari_paket(proyek, "LAPORAN FISIK.xlsx", None, base)
    except Exception:
        return []
    hasil = []
    for p in daftar:
        if not os.path.exists(p["data"]):
            continue
        folders = [f for f in p["src"] if f]
        gambar = {k: bool(bl.cari_gambar_di(folders, k)) for k, _ in GAMBAR_PAKET}
        minggu, n_foto = [], 0
        for k in range(1, len(bl.ROMAWI)):
            f = bl.foto_minggu(folders, k)
            if f:
                minggu.append(k)
                n_foto += len(f)
        hasil.append({"label": p["label"] or os.path.basename(os.path.dirname(p["data"])),
                      "nama_filter": p["label"], "xlsx": os.path.basename(p["data"]),
                      "gambar": gambar, "minggu": minggu, "n_foto": n_foto})
    return hasil


def rentang(nums):
    if not nums:
        return ""
    bag, a, b = [], nums[0], nums[0]
    for n in nums[1:]:
        if n == b + 1:
            b = n
        else:
            bag.append(f"{a}–{b}" if b > a else str(a))
            a = b = n
    bag.append(f"{a}–{b}" if b > a else str(a))
    return ", ".join(bag)


# ------------------------------------------------------------------ aplikasi
class App(ctk.CTk):
    NAV = (("dash", "⌂", "Dashboard"), ("pengawasan", "▤", "Laporan Pengawasan"), ("fisik", "▦", "Laporan Fisik"),
           ("estimasi", "∑", "Estimasi RAB"))

    def __init__(self):
        self.cfg = muat_cfg()
        self._siapkan_proyek()
        ctk.set_appearance_mode(self.cfg.get("tema", "Light"))
        ctk.set_default_color_theme("blue")
        super().__init__(fg_color=ui.BG)
        ui.IKON.update(ico=os.path.join(SKILL_DIR, "src", "ikon.ico"), png=os.path.join(SKILL_DIR, "src", "ikon.png"))
        ui.pasang_ikon(self)
        self.title(f"Civil AI Workspace v{VERSI}")
        self.geometry("1240x860")
        self.minsize(1000, 680)
        self.q = queue.Queue()
        self.proses = None
        self.file_terakhir = ""
        self.baris_progres = False
        self._thumb = {}
        self.tombol_fisik, self.paket2 = [], []
        self._gaya()
        self.report_callback_exception = self._galat_tk
        self._bangun()
        self.after(100, self._baca_antrian)
        self.after(300, self.cek_ollama)
        self.after(2500, lambda: (__import__("pembaru").bersihkan_sisa(), self.cek_update(diam=True)))
        self.protocol("WM_DELETE_WINDOW", self._tutup)

    def _galat_tk(self, jenis, nilai, tb):
        """Error di tombol/jendela: di .exe tidak ada konsol, jadi tampilkan ke pengguna."""
        import traceback
        teks = "".join(traceback.format_exception(jenis, nilai, tb))
        try:
            self._tulis(teks, "err")
            os.makedirs(DATA_APP, exist_ok=True)
            with open(os.path.join(DATA_APP, "error_terakhir.txt"), "w", encoding="utf-8") as f:
                f.write(teks)
        except Exception:  # noqa: BLE001
            pass
        messagebox.showerror("Terjadi error", f"{nilai}\n\nDetail tersimpan di:\n"
                             f"{os.path.join(DATA_APP, 'error_terakhir.txt')}", parent=self)

    def _gaya(self):
        ui.gaya_ttk(self)

    def ganti_tema(self, nilai):
        mode = {"Terang": "Light", "Gelap": "Dark", "Sistem": "System"}[nilai]
        ctk.set_appearance_mode(mode)
        self.cfg["tema"] = mode
        self.after(50, self._gaya)
        try:
            self.log.tag_config("info", foreground=ui.warna(ui.AKSEN))
        except Exception:  # noqa: BLE001
            pass

    # ------------------------------------------------------------ susunan
    def _bangun(self):
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)
        # ---- sidebar
        sb = self.sidebar = ctk.CTkFrame(self, width=232, corner_radius=0, fg_color=ui.PANEL, border_width=0)
        sb.grid(row=0, column=0, sticky="nsw")
        sb.grid_propagate(False)
        sb.pack_propagate(False)
        merek = ctk.CTkFrame(sb, fg_color="transparent")
        merek.pack(fill="x", padx=18, pady=(22, 18))
        try:
            from PIL import Image as _Img
            self._logo = ctk.CTkImage(_Img.open(ui.IKON["png"]), size=(38, 38))
            ctk.CTkLabel(merek, text="", image=self._logo, width=38).pack(side="left")
        except Exception:  # noqa: BLE001
            ctk.CTkLabel(merek, text="◆", font=ui.huruf(22, True), text_color=ui.AKSEN, width=28).pack(side="left")
        tt = ctk.CTkFrame(merek, fg_color="transparent")
        tt.pack(side="left", padx=(8, 0))
        ctk.CTkLabel(tt, text="Civil AI", font=ui.huruf(17, True), text_color=ui.TEKS, anchor="w").pack(anchor="w")
        ctk.CTkLabel(tt, text="Workspace", font=ui.huruf(11), text_color=ui.REDUP, anchor="w").pack(anchor="w")
        ctk.CTkLabel(sb, text="MENU", font=ui.huruf(10, True), text_color=ui.REDUP, anchor="w").pack(
            fill="x", padx=22, pady=(4, 4))
        self.nav = {}
        for key, ikon, teks in self.NAV:
            b = ctk.CTkButton(sb, text=f"  {ikon}   {teks}", anchor="w", height=40, corner_radius=10,
                              font=ui.huruf(13, True), fg_color="transparent", text_color=ui.TEKS,
                              hover_color=ui.SEKUNDER_HOVER, command=lambda k=key: self.tampil(k))
            b.pack(fill="x", padx=12, pady=2)
            self.nav[key] = b
        bawah = ctk.CTkFrame(sb, fg_color="transparent")
        bawah.pack(side="bottom", fill="x", padx=14, pady=16)
        self.info_update = None
        self.b_update = ctk.CTkButton(bawah, text="⬆  Update tersedia", height=36, corner_radius=10,
                                      fg_color=ui.PERINGATAN, hover_color=("#DC6803", "#F79009"),
                                      text_color=("#FFFFFF", "#111111"), font=ui.huruf(13, True),
                                      command=self.perbarui)  # dipasang saat ada pembaruan
        self.f_update = ctk.CTkFrame(bawah, fg_color="transparent")
        self.f_update.pack(fill="x")
        ctk.CTkLabel(bawah, text="Tampilan", font=ui.huruf(10, True), text_color=ui.REDUP, anchor="w").pack(
            fill="x", pady=(10, 4))
        self.seg_tema = ctk.CTkSegmentedButton(bawah, values=["Terang", "Gelap", "Sistem"], command=self.ganti_tema,
                                               font=ui.huruf(12), selected_color=ui.AKSEN,
                                               selected_hover_color=ui.AKSEN_HOVER, unselected_color=ui.KARTU,
                                               unselected_hover_color=ui.SEKUNDER_HOVER, fg_color=ui.GARIS,
                                               text_color=ui.TEKS, height=30)
        self.seg_tema.set({"Light": "Terang", "Dark": "Gelap", "System": "Sistem"}.get(self.cfg.get("tema", "Light"),
                                                                                     "Terang"))
        self.seg_tema.pack(fill="x")
        import pembaru
        bd = pembaru.build_sendiri()
        teks = f"Versi {VERSI}" + (f"  ·  build {bd['build']}" if bd["build"] else "  ·  kode sumber")
        self.l_versi = ctk.CTkLabel(bawah, text=teks, font=ui.huruf(11), text_color=ui.REDUP, anchor="w")
        self.l_versi.pack(fill="x", pady=(12, 2))
        bu = ctk.CTkFrame(bawah, fg_color="transparent")
        bu.pack(fill="x")
        ctk.CTkButton(bu, text="Cek update", width=96, height=28, corner_radius=8, font=ui.huruf(12),
                      fg_color="transparent", border_width=1, border_color=ui.GARIS, text_color=ui.TEKS,
                      hover_color=ui.SEKUNDER_HOVER, command=lambda: self.cek_update(diam=False)).pack(side="left")
        self.v_cek_update = tk.BooleanVar(value=self.cfg.get("cek_update", True))
        ctk.CTkSwitch(bu, text="Otomatis", variable=self.v_cek_update, onvalue=True, offvalue=False,
                      font=ui.huruf(11), text_color=ui.REDUP, progress_color=ui.AKSEN, switch_width=32,
                      switch_height=16, command=lambda: self.cfg.update(cek_update=self.v_cek_update.get())).pack(
            side="left", padx=(10, 0))
        # ---- area utama
        utama = self.utama = ctk.CTkFrame(self, fg_color="transparent", corner_radius=0)
        utama.grid(row=0, column=1, sticky="nsew")
        kepala = ctk.CTkFrame(utama, fg_color="transparent")
        kepala.pack(fill="x", padx=28, pady=(22, 10))
        self.lbl_judul = ctk.CTkLabel(kepala, text="", font=ui.huruf(24, True), text_color=ui.TEKS, anchor="w")
        self.lbl_judul.pack(anchor="w")
        self.lbl_sub = ctk.CTkLabel(kepala, text="", font=ui.huruf(13), text_color=ui.REDUP, anchor="w",
                                    justify="left", wraplength=900)
        self.lbl_sub.pack(anchor="w", pady=(2, 0))
        self._log()
        self.wadah = ctk.CTkFrame(utama, fg_color="transparent", corner_radius=0)
        self.wadah.pack(fill="both", expand=True)
        self.hal = {k: ctk.CTkScrollableFrame(self.wadah, fg_color="transparent", corner_radius=0,
                                              scrollbar_button_color=ui.GARIS,
                                              scrollbar_button_hover_color=ui.REDUP)
                    for k in ("dash", "pengawasan", "fisik")}
        self.hal["estimasi"] = ctk.CTkFrame(self.wadah, fg_color="transparent", corner_radius=0)
        self.estimasi = None
        self._hal_dashboard(self.hal["dash"])
        self._hal_fisik(self.hal["fisik"])
        hp = self.hal["pengawasan"]
        self._bar_proyek(hp)
        self.nb = ttk.Notebook(hp)
        self.nb.pack(fill="x", padx=24, pady=(4, 0))
        t1, t2, t3 = (ttk.Frame(self.nb) for _ in range(3))
        self.nb.add(t1, text="  1. Sumber laporan fisik  ")
        self.nb.add(t2, text="  2. Data kontrak & logo  ")
        self.nb.add(t3, text="  3. Buat laporan  ")
        self._tab_sumber(t1)
        self._tab_kontrak(t2)
        self._tab_buat(t3)
        self._muat_awal()
        self.nb.select(2 if self.paket and self._kontrak_terisi() else (0 if not self.paket else 1))
        self.tampil(self.cfg.get("halaman_terakhir") if self.cfg.get("buka_terakhir") else "dash")

    # ------------------------------------------------------------ halaman
    JUDUL = {"dash": ("Selamat datang", "Pilih aplikasi untuk mulai bekerja."),
             "pengawasan": ("Laporan Pengawasan", "Excel · Word · PDF · PowerPoint dari laporan fisik kontraktor. "
                                                   "Angka dihitung script; AI lokal hanya menulis narasi."),
             "fisik": ("Laporan Fisik", "MC-0 · Kurva S · Mingguan · Bulanan · Harian · MC-100 · CCO — semua "
                                        "berdasar RAB, sampul otomatis."),
             "estimasi": ("Estimasi RAB", "RAB berbasis AHSP · Rekap · RAP & margin · Kebutuhan bahan · Jadwal & "
                                          "kurva S · Progres — dihitung di aplikasi, ekspor Excel / PDF.")}

    def tampil(self, nama):
        if nama not in self.hal:
            nama = "dash"
        if nama == "estimasi" and self.estimasi is None:  # dibangun saat pertama dibuka
            try:
                import gui_estimasi
                self.estimasi = gui_estimasi.HalamanEstimasi(self, self.hal["estimasi"], DATA_APP)
            except Exception as e:  # noqa: BLE001
                import traceback
                traceback.print_exc()
                messagebox.showerror("Estimasi RAB", f"Gagal membuka Estimasi RAB:\n{e}", parent=self)
                nama = "dash"
        for h in self.hal.values():
            h.pack_forget()
        self.hal[nama].pack(fill="both", expand=True)
        judul, sub = self.JUDUL[nama]
        self.lbl_judul.configure(text=judul)
        self.lbl_sub.configure(text=sub)
        for k, b in self.nav.items():
            aktif = k == nama
            b.configure(fg_color=ui.AKSEN_LEMBUT if aktif else "transparent",
                        text_color=ui.AKSEN if aktif else ui.TEKS)
        if nama in ("dash", "estimasi"):
            self.f_log.pack_forget()
        else:
            # di bawah lebih dulu supaya tetap terlihat walau layar laptop pendek
            self.f_log.pack(side="bottom", fill="x", padx=28, pady=(6, 18), before=self.wadah)
        self.halaman = nama
        self.cfg["halaman_terakhir"] = nama

    def _hal_dashboard(self, f):
        isi = ctk.CTkFrame(f, fg_color="transparent")
        isi.pack(fill="both", expand=True, padx=24, pady=(4, 10))
        kartu = (("▤", "Laporan Pengawasan", "Laporan mingguan & bulanan, laporan akhir, PPT presentasi, dan laporan "
                  "lengkap 1 PDF — dari laporan fisik kontraktor.", "pengawasan"),
                 ("▦", "Laporan Fisik", "Dari RAB: MC-0, kurva S, laporan mingguan / bulanan / harian, MC-100, CCO "
                  "addendum — sampul otomatis.", "fisik"),
                 ("∑", "Estimasi RAB", "RAB dari database AHSP, rekap, RAP & margin, kebutuhan bahan, jadwal & "
                  "kurva S, progres lapangan — ekspor Excel / PDF.", "estimasi"),
                 ("⌗", "Rekap CAD", "Rekap panjang / luas / jumlah objek per layer dari AutoCAD ke Excel.", None))
        for i, (ikon, judul, ket, hal) in enumerate(kartu):
            k = ui.Kartu(isi)
            k.grid(row=i // 2, column=i % 2, sticky="nsew", padx=8, pady=8)
            atas = ctk.CTkFrame(k, fg_color="transparent")
            atas.pack(fill="x", padx=22, pady=(22, 0))
            ctk.CTkLabel(atas, text=ikon, width=44, height=44, corner_radius=12, font=ui.huruf(20, True),
                         fg_color=ui.AKSEN_LEMBUT if hal else ui.SEKUNDER_HOVER,
                         text_color=ui.AKSEN if hal else ui.REDUP).pack(side="left")
            if not hal:
                ctk.CTkLabel(atas, text="Segera hadir", height=24, corner_radius=12, font=ui.huruf(11, True),
                             fg_color=ui.SEKUNDER_HOVER, text_color=ui.REDUP, width=100).pack(side="right")
            ctk.CTkLabel(k, text=judul, font=ui.huruf(18, True), text_color=ui.TEKS if hal else ui.REDUP,
                         anchor="w").pack(fill="x", padx=22, pady=(14, 2))
            ctk.CTkLabel(k, text=ket, font=ui.huruf(13), text_color=ui.REDUP, anchor="w", justify="left",
                         wraplength=400).pack(fill="x", padx=22, pady=(0, 16))
            if hal:
                ui.Button(k, text="Buka  →", style="Aksi.TButton", command=lambda h=hal: self.tampil(h)).pack(
                    anchor="w", padx=22, pady=(0, 22))
                for w in (k, atas) + tuple(k.winfo_children()):
                    if not isinstance(w, ctk.CTkButton):
                        w.bind("<Button-1>", lambda e, h=hal: self.tampil(h))
            else:
                ctk.CTkFrame(k, fg_color="transparent", height=10).pack(pady=(0, 12))
        for c in range(2):
            isi.grid_columnconfigure(c, weight=1, uniform="kartu")

    # ------------------------------------------------------------ pembaruan aplikasi
    def cek_update(self, diam=True):
        import pembaru
        if diam and (not self.cfg.get("cek_update", True) or not FROZEN):
            return

        def kerja():
            try:
                hasil = ("ok", pembaru.cek())
            except Exception as e:  # noqa: BLE001
                hasil = ("galat", e)
            self.after(0, lambda: self._hasil_cek_update(hasil, diam))
        threading.Thread(target=kerja, daemon=True).start()

    def _hasil_cek_update(self, hasil, diam):
        jenis, isi = hasil
        if jenis == "galat":
            if not diam:
                messagebox.showwarning("Cek update", f"Tidak bisa cek pembaruan:\n{isi}", parent=self)
            return
        self.info_update = isi
        if isi:
            self.b_update.configure(text=f"⬆  Update tersedia (build {isi['build']})")
            self.b_update.pack(in_=self.f_update, fill="x")
            if not diam:
                self.perbarui()
        else:
            self.b_update.pack_forget()
            if not diam:
                messagebox.showinfo("Cek update", "Aplikasi sudah versi terbaru.", parent=self)

    def perbarui(self):
        import pembaru
        info = self.info_update
        if not info:
            return
        if self.proses:
            messagebox.showinfo("Update", "Tunggu proses yang sedang berjalan selesai dulu.", parent=self)
            return
        sendiri = pembaru.build_sendiri()
        teks = (f"Versi sekarang: {sendiri['versi']} (build {sendiri['build']})\n"
                f"Versi baru: {info.get('versi')} (build {info['build']}, {info.get('waktu', '')})\n\n"
                + (f"Perubahan terakhir:\n{info['catatan']}\n\n" if info.get("catatan") else ""))
        if not pembaru.bisa_dipasang():
            messagebox.showinfo("Update", teks + "Dijalankan dari kode sumber: perbarui lewat git pull.", parent=self)
            return
        if not messagebox.askyesno("Update", teks + "Unduh dan pasang sekarang? Aplikasi akan dibuka ulang "
                                   "(data & pengaturan tetap aman).", parent=self):
            return
        JendelaUpdate(self, info)

    # kartu dashboard Laporan Fisik: (kunci, judul, masukan, keterangan, aktif)
    KARTU_FISIK = (
        ("mc0", "Buat MC-0", "RAB", "Pilih file → scan → pilih sheet RAB (analisa dicek, kuning) → Database, RAB, MC-0", True),
        ("kurva", "Buat Kurva S", "MC-0", "Time schedule & kurva S rencana: jadwal otomatis per tahap kerja, "
         "bisa dikoreksi sebelum jadi", True),
        ("mingguan", "Buat Laporan Mingguan", "Kurva S (sheet TS)", "1 blok per minggu, volume 'dalam minggu ini' draf "
         "dari rencana atau kosong; rencana/realisasi/deviasi; sampul tiap minggu", True),
        ("bulanan", "Buat Laporan Bulanan", "Laporan Mingguan", "Rekap tiap 4 minggu (bulan I = minggu 1-4, ...), 1 sheet "
         "per bulan, sampul tiap bulan", True),
        ("harian", "Buat Laporan Harian", "Laporan Mingguan", "Volume minggu dibagi ke hari kerja, tenaga AHSP, "
         "alat & bahan H-1, sheet noted", True),
        ("mc100", "Buat MC-100", "MC-0 + Laporan Mingguan", "Volume = realisasi s/d minggu terakhir (tanpa addendum "
         "& selesai 100 % = MC-0) + sampul", True),
        ("cco", "CCO / Addendum", "MC-0 (+ RAB addendum)", "Sheet CCO: MC0 | CCO | tambah/kurang, dari RAB addendum "
         "dan/atau isian tabel; sesudahnya Kurva S dari sheet CCO = TS Add, Mingguan Add, Bulanan Add", True),
        ("realpel", "Realisasi Pelaksanaan", "Kurva S + Laporan Mingguan", "Kurva S rencana vs realisasi (link ke TS & "
         "Mingguan), realisasi per minggu / kumulatif / deviasi, grafik kurva S + sampul", True),
    )

    IKON_FISIK = {"mc0": "Σ", "kurva": "∿", "mingguan": "▥", "bulanan": "▤", "harian": "☰", "mc100": "✓", "cco": "⇄",
                  "realpel": "↗"}

    def _hal_fisik(self, f):
        # variabel lama tetap ada (konfigurasi tersimpan), tidak ditampilkan
        self.v_fisik2, self.v_out2 = tk.StringVar(), tk.StringVar()
        self.f_paket2 = ttk.Frame(f)
        nb = self.nb_fisik = ui.Notebook(f)
        nb.pack(fill="both", expand=True, padx=32)
        t_lengkap = ctk.CTkFrame(nb, fg_color="transparent")
        f = ctk.CTkFrame(nb, fg_color="transparent")  # tab per laporan (isi lama)
        nb.add(t_lengkap, text="  1. Laporan Lengkap  ")
        nb.add(f, text="  2. Per Laporan  ")
        nb.select(0 if self.cfg.get("tab_fisik", 0) == 0 else 1)
        nb._seg.configure(command=lambda nama: (nb._pilih_nama(nama),
                                                self.cfg.__setitem__("tab_fisik", nb.index())))
        self._tab_lengkap(t_lengkap)
        alur = ctk.CTkFrame(f, fg_color="transparent")
        alur.pack(fill="x", padx=0, pady=(0, 10))
        for i, t in enumerate(("RAB", "MC-0", "Kurva S", "Mingguan", "Bulanan / Harian / MC-100")):
            if i:
                ctk.CTkLabel(alur, text="→", font=ui.huruf(13), text_color=ui.REDUP).pack(side="left", padx=6)
            ctk.CTkLabel(alur, text=f"  {t}  ", height=26, corner_radius=13, font=ui.huruf(12, True),
                         fg_color=ui.AKSEN_LEMBUT, text_color=ui.AKSEN).pack(side="left")
        ctk.CTkLabel(f, text="Tiap tombol meminta file masukannya sendiri; hasil bisa disimpan ke file yang sama "
                             "atau sebagai file baru.", font=ui.huruf(12), text_color=ui.REDUP, anchor="w").pack(
            fill="x", padx=2, pady=(0, 6))
        grid = ctk.CTkFrame(f, fg_color="transparent")
        grid.pack(fill="both", expand=True, padx=0)
        for i, (key, judul, masukan, ket, aktif) in enumerate(self.KARTU_FISIK):
            k = ui.Kartu(grid)
            k.grid(row=i // 3, column=i % 3, sticky="nsew", padx=8, pady=8)
            atas = ctk.CTkFrame(k, fg_color="transparent")
            atas.pack(fill="x", padx=18, pady=(18, 0))
            ctk.CTkLabel(atas, text=self.IKON_FISIK.get(key, "•"), width=38, height=38, corner_radius=10,
                         font=ui.huruf(17, True), fg_color=ui.AKSEN_LEMBUT if aktif else ui.SEKUNDER_HOVER,
                         text_color=ui.AKSEN if aktif else ui.REDUP).pack(side="left")
            ctk.CTkLabel(atas, text=judul, font=ui.huruf(15, True), text_color=ui.TEKS, anchor="w").pack(
                side="left", padx=(12, 0))
            ctk.CTkLabel(k, text=f"Butuh: {masukan}", height=22, corner_radius=11, font=ui.huruf(11, True),
                         fg_color=ui.SEKUNDER_HOVER, text_color=ui.REDUP).pack(anchor="w", padx=18, pady=(12, 0))
            ctk.CTkLabel(k, text=ket + ("" if aktif else "  — segera hadir"), font=ui.huruf(12),
                         text_color=ui.REDUP, anchor="w", justify="left", wraplength=280).pack(
                fill="x", padx=18, pady=(8, 12))
            b = ui.Button(k, text="Buat  →", style="Aksi.TButton", state="normal" if aktif else "disabled",
                          command=lambda kk=key: self.buat_fisik(kk))
            b.pack(side="bottom", anchor="w", padx=18, pady=(0, 18))
            if aktif:
                self.tombol_fisik.append(b)
        for c in range(3):
            grid.grid_columnconfigure(c, weight=1, uniform="kartu")

    def _tab_lengkap(self, f):
        """Tab 'Laporan Lengkap': semua laporan fisik dari 1 file RAB sekali jalan, pilih lewat checklist."""
        k = ui.Kartu(f)
        k.pack(fill="x", pady=(0, 10))
        atas = ctk.CTkFrame(k, fg_color="transparent")
        atas.pack(fill="x", padx=24, pady=(22, 0))
        ctk.CTkLabel(atas, text="★", width=48, height=48, corner_radius=12, font=ui.huruf(22, True),
                     fg_color=ui.AKSEN_LEMBUT, text_color=ui.AKSEN).pack(side="left")
        judul = ctk.CTkFrame(atas, fg_color="transparent")
        judul.pack(side="left", padx=(14, 0), fill="x", expand=True)
        ctk.CTkLabel(judul, text="Buat Laporan Lengkap", font=ui.huruf(20, True), text_color=ui.TEKS,
                     anchor="w").pack(fill="x")
        ctk.CTkLabel(judul, text="Dari 1 file RAB langsung jadi 1 file laporan fisik: pilih laporan yang dibuat "
                                 "lewat checklist, sisanya otomatis.", font=ui.huruf(13), text_color=ui.REDUP,
                     anchor="w", justify="left", wraplength=760).pack(fill="x")
        alur = ctk.CTkFrame(k, fg_color="transparent")
        alur.pack(fill="x", padx=24, pady=(18, 0))
        for i, (key, t) in enumerate((("mc0", "MC-0"), ("kurva", "Kurva S"), ("mingguan", "Mingguan"),
                                      ("bulanan", "Bulanan"), ("harian", "Harian"), ("cco", "CCO"),
                                      ("realpel", "Realisasi"), ("mc100", "MC-100"))):
            if i:
                ctk.CTkLabel(alur, text="→", font=ui.huruf(13), text_color=ui.REDUP).pack(side="left", padx=5)
            ctk.CTkLabel(alur, text=f" {self.IKON_FISIK.get(key, '')}  {t} ", height=28, corner_radius=14,
                         font=ui.huruf(12, True), fg_color=ui.AKSEN_LEMBUT, text_color=ui.AKSEN).pack(side="left")
        poin = ("Checklist laporan: MC-0 (wajib) · Kurva S · Mingguan · Bulanan · Harian · CCO / Addendum · "
                "Realisasi Pelaksanaan · MC-100 — "
                "laporan yang dibutuhkan ikut tercentang otomatis",
                "Semua sheet di satu file dan saling link (RAB → MC-0 → TS → Mingguan → Bulanan; data kontrak dari "
                "Database) — ubah sekali, semua ikut",
                "Sampul tiap laporan di sheet COVER; CCO otomatis lanjut ke TS Add & Mingguan Add",
                "Bila satu langkah gagal, langkah sebelumnya tetap tersimpan dan bisa dilanjutkan dari tab "
                "'Per Laporan'")
        for t in poin:
            ctk.CTkLabel(k, text="•  " + t, font=ui.huruf(12), text_color=ui.REDUP, anchor="w", justify="left",
                         wraplength=820).pack(fill="x", padx=26, pady=(8, 0))
        b = ui.Button(k, text="Buat Laporan Lengkap  →", style="Aksi.TButton",
                      command=lambda: JendelaLengkap(self, self.cfg.get("laporan_lengkap", {}).get("output", "")
                                                     or self.cfg.get("lengkap", {}).get("output", ""), mode="semua"))
        b.pack(anchor="w", padx=24, pady=(18, 24))
        self.tombol_fisik.append(b)
        ctk.CTkLabel(f, text="Butuh satu laporan saja, atau melanjutkan file yang sudah ada? Pakai tab "
                             "'2. Per Laporan'.", font=ui.huruf(12), text_color=ui.REDUP, anchor="w").pack(
            fill="x", padx=2)

    def buat_fisik(self, jenis):
        if jenis == "mc0":
            JendelaLengkap(self, self.cfg.get("lengkap", {}).get("output", ""), mode="mc0")
        elif jenis == "kurva":
            JendelaKurvaS(self)
        elif jenis == "cco":
            JendelaCCO(self)
        elif jenis in ("harian", "mingguan", "bulanan", "mc100", "realpel"):
            JendelaMasukan(self, jenis)

    def _pilih_file_fisik(self):
        p = filedialog.askopenfilename(title="Pilih file laporan fisik", filetypes=[("Excel", "*.xlsx"), ("Semua", "*.*")])
        if p:
            self.v_fisik2.set(os.path.normpath(p))

    def _fisik2_berubah(self):
        for w in self.f_paket2.winfo_children():
            w.destroy()
        path = self.v_fisik2.get().strip()
        self.paket2 = []
        if os.path.isfile(path):
            ttk.Label(self.f_paket2, text=os.path.basename(path)).pack(side="left")
            return
        for p in paket_di(path):
            v = tk.BooleanVar(value=True)
            ttk.Checkbutton(self.f_paket2, text=p["label"], variable=v).pack(side="left", padx=(0, 12))
            self.paket2.append((p["nama_filter"] or p["label"], v))
        if not self.paket2:
            ttk.Label(self.f_paket2, text="⚠ tidak ada laporan fisik .xlsx" if path else "pilih folder dulu",
                      style="Kecil.TLabel").pack(side="left")

    def output_fisik(self):
        out = self.v_out2.get().strip()
        if out:
            return out
        p = self.v_fisik2.get().strip()
        if not p:
            return ""
        akar = os.path.dirname(p) if os.path.isfile(p) else bl.lokasi_data(p)[0]
        return os.path.join(akar, "LAPORAN FISIK")

    def _arg_fisik(self):
        p = self.v_fisik2.get().strip()
        if not p or not os.path.exists(p):
            messagebox.showerror("Laporan fisik", "Pilih folder DATA FISIK atau file laporan fisik dulu.")
            return None
        a = [os.path.join(HERE, "laporan_fisik.py"), p, "--output", self.output_fisik()]
        if self.paket2:
            dipilih = [n for n, v in self.paket2 if v.get()]
            if not dipilih:
                messagebox.showerror("Paket", "Centang minimal satu paket.")
                return None
            if len(dipilih) < len(self.paket2):
                for n in dipilih:
                    a += ["--paket", n]
        self._simpan()
        return a

    def fisik_cek(self):
        a = self._arg_fisik()
        if a:
            self.jalankan(a + ["--cek"], "Cek laporan fisik")

    def _file_paket_fisik(self):
        """[(label, path xlsx)] paket yang dicentang di halaman Laporan Fisik."""
        p = self.v_fisik2.get().strip()
        if os.path.isfile(p):
            return [(os.path.splitext(os.path.basename(p))[0], p)]
        pilih = {n for n, v in self.paket2 if v.get()}
        proyek, base = bl.lokasi_data(p) if p else (None, None)
        if not p:
            return []
        return [(x["label"] or os.path.basename(os.path.dirname(x["data"])), x["data"])
                for x in bl.cari_paket(proyek, "LAPORAN FISIK.xlsx", None, base)
                if os.path.exists(x["data"]) and ((x["label"] or x["nama"]) in pilih or not self.paket2)]

    def fisik_input(self):
        paket = self._file_paket_fisik()
        if not paket:
            messagebox.showerror("Laporan fisik", "Pilih folder/file laporan fisik dan centang paketnya dulu.")
            return
        JendelaInput(self, paket)

    def fisik_generate(self):
        a = self._arg_fisik()
        if a:
            JendelaGenerate(self, a)

    def fisik_lengkap(self):
        JendelaLengkap(self, self.output_fisik())

    def fisik_cetak(self):
        a = self._arg_fisik()
        if not a:
            return
        if not IS_WIN:
            messagebox.showwarning("Butuh Windows", "Cetak PDF laporan fisik butuh Windows + Microsoft Excel.")
            return
        JendelaCetak(self, a)

    def fisik_kurva(self):
        a = self._arg_fisik()
        if a:
            self.jalankan(a + ["--kurva-s"], "Kurva S")

    def _tab_kontrak(self, f):
        kiri = ttk.LabelFrame(f, text="Data kontrak konsultan pengawas", padding=8)
        kiri.pack(side="left", fill="both", expand=True, padx=(0, 6))
        self.v_k = {}
        for i, (lbl, key, ket) in enumerate(FIELD_KONTRAK):
            ttk.Label(kiri, text=lbl, width=18).grid(row=i, column=0, sticky="w", pady=2)
            v = tk.StringVar()
            ttk.Entry(kiri, textvariable=v).grid(row=i, column=1, sticky="ew", pady=2)
            if ket:
                ttk.Label(kiri, text=ket, style="Kecil.TLabel").grid(row=i, column=2, sticky="w", padx=6)
            self.v_k[key] = v
        kiri.columnconfigure(1, weight=1)
        bb = ttk.Frame(kiri)
        bb.grid(row=len(FIELD_KONTRAK), column=0, columnspan=3, sticky="w", pady=(8, 0))
        ttk.Button(bb, text="Impor data kontrak (Word / Excel / txt)…", style="Aksi.TButton",
                   command=self.impor_kontrak).pack(side="left")
        ttk.Button(bb, text="Simpan", command=self.simpan_data).pack(side="left", padx=6)
        ttk.Label(kiri, text="Impor hanya mengisi data PENGAWASAN; data kontraktor diambil dari laporan fisik.",
                  style="Kecil.TLabel").grid(row=len(FIELD_KONTRAK) + 1, column=0, columnspan=3, sticky="w",
                                             pady=(4, 0))
        fk = ttk.LabelFrame(kiri, text="Kontraktor fisik (otomatis dari laporan fisik terpilih)", padding=6)
        fk.grid(row=len(FIELD_KONTRAK) + 2, column=0, columnspan=3, sticky="ew", pady=(10, 0))
        kol = ("lokasi", "kontraktor", "nospk", "tglspk", "nilai", "waktu")
        self.tv_kon = ttk.Treeview(fk, columns=kol, show="headings", height=3, selectmode="none")
        for c, judul, w in (("lokasi", "Lokasi", 150), ("kontraktor", "Kontraktor penyedia", 170),
                            ("nospk", "No. SPK", 190), ("tglspk", "Tanggal SPK", 100), ("nilai", "Nilai kontrak", 120),
                            ("waktu", "Waktu", 70)):
            self.tv_kon.heading(c, text=judul)
            self.tv_kon.column(c, width=w, anchor="w", stretch=c in ("lokasi", "kontraktor", "nospk"))
        self.tv_kon.pack(fill="x")

        kanan = ttk.Frame(f)
        kanan.pack(side="left", fill="both", expand=True, padx=(6, 0))
        fl = ttk.LabelFrame(kanan, text="Logo & tanda tangan", padding=8)
        fl.pack(fill="x")
        self.v_logo, self.lbl_thumb = {}, {}
        for i, (lbl, key, ket) in enumerate(LOGO):
            ttk.Label(fl, text=lbl).grid(row=i * 2, column=0, sticky="w")
            v = tk.StringVar()
            ttk.Entry(fl, textvariable=v, width=22).grid(row=i * 2, column=1, sticky="ew", padx=4)
            ttk.Button(fl, text="Pilih…", width=7, command=lambda k=key: self.pilih_logo(k)).grid(row=i * 2, column=2)
            baris = ttk.Frame(fl)
            baris.grid(row=i * 2 + 1, column=1, columnspan=2, sticky="w", padx=4, pady=(2, 6))
            th = tk.Label(baris, bd=1, relief="solid", bg="white", text="", fg="#595959")
            th.pack(side="left")
            ttk.Label(baris, text=ket, style="Kecil.TLabel", wraplength=120, justify="left").pack(side="left", padx=6)
            v.trace_add("write", lambda *_, k=key: self._pratinjau(k))
            self.v_logo[key], self.lbl_thumb[key] = v, th
        fl.columnconfigure(1, weight=1)
        fi = ttk.LabelFrame(kanan, text="Ilustrasi & peta lokasi per paket", padding=8)
        fi.pack(fill="x", pady=(8, 0))
        bi = ttk.Frame(fi)
        bi.pack(fill="x")
        ttk.Label(bi, text="Paket").pack(side="left")
        self.v_paket_gbr = tk.StringVar()
        self.cb_paket_gbr = ttk.Combobox(bi, textvariable=self.v_paket_gbr, values=[], state="readonly", width=34)
        self.cb_paket_gbr.bind("<<ComboboxSelected>>", lambda e: self._tampil_ilustrasi())
        self.cb_paket_gbr.pack(side="left", padx=6, fill="x", expand=True)
        self.grid_gbr = ttk.Frame(fi)
        self.grid_gbr.pack(fill="x", pady=(6, 0))
        ttk.Label(fi, text="Klik kotak untuk memilih / mengganti gambar (.png/.jpg). File dipakai dari tempatnya (tidak disalin).",
                  style="Kecil.TLabel", wraplength=230,
                  justify="left").pack(anchor="w", pady=(4, 0))
        self._thumb_gbr = []
        fc = ttk.LabelFrame(kanan, text="Catatan pengawas", padding=8)
        fc.pack(fill="both", expand=True, pady=(8, 0))
        ttk.Label(fc, text="Catatan default tiap minggu").pack(anchor="w")
        self.v_catatan = tk.StringVar()
        ttk.Entry(fc, textvariable=self.v_catatan).pack(fill="x")
        ttk.Label(fc, text="Kendala (satu per baris)").pack(anchor="w", pady=(6, 0))
        self.t_kendala = ctk.CTkTextbox(fc, height=70, font=ui.huruf(12), border_width=1, border_color=ui.GARIS,
                                        fg_color=ui.KARTU, text_color=ui.TEKS, corner_radius=8)
        self.t_kendala.pack(fill="both", expand=True)

    # ------------------------------------------------------------ tab 1: sumber laporan fisik
    def _tab_sumber(self, f):
        self.v_fisik = tk.StringVar()  # folder laporan fisik versi lama (hanya untuk pindah ke daftar file)
        k = ui.Kartu(f)
        k.pack(fill="x", pady=(0, 10))
        atas = ctk.CTkFrame(k, fg_color="transparent")
        atas.pack(fill="x", padx=20, pady=(16, 4))
        ctk.CTkLabel(atas, text="File laporan fisik", font=ui.huruf(16, True), text_color=ui.TEKS,
                     anchor="w").pack(side="left")
        for teks, cmd in (("Periksa ulang", self._muat_paket),
                          ("Hapus dari daftar", self._hapus_file), ("+ Tambah file…", self._tambah_file)):
            ttk.Button(atas, text=teks, command=cmd,
                       style="Aksi.TButton" if teks.startswith("+") else "TButton").pack(side="right", padx=(6, 0))
        fm = ttk.Frame(k)
        fm.pack(fill="x", padx=20, pady=(2, 4))
        self.v_mode = tk.StringVar(value="satu")
        ttk.Radiobutton(fm, text="Satu paket (1 lokasi / 1 kontraktor)", value="satu", variable=self.v_mode,
                        command=self._ganti_mode).pack(side="left")
        ttk.Radiobutton(fm, text="Banyak lokasi / kontraktor (laporan gabungan, pembatas per lokasi)",
                        value="banyak", variable=self.v_mode, command=self._ganti_mode).pack(side="left", padx=16)
        ctk.CTkLabel(k, text="Sumber laporan = file Excel laporan fisik hasil menu Laporan Fisik (dikenali dari "
                             "sheet Laporan Mingguan). Tiap file = 1 paket / lokasi; centang di kolom Pilih. "
                             "Foto dokumentasi dipilih per minggu saat Buat Laporan Mingguan / Bulanan (tombol Foto…). Ilustrasi "
                             "(denah / tampak / potongan) & peta lokasi dipilih per paket di tab '2. Data kontrak'. "
                             "Semua tersimpan di proyek ini.", font=ui.huruf(12), text_color=ui.REDUP, anchor="w",
                     justify="left", wraplength=1000).pack(fill="x", padx=20)
        kol = ("pilih", "paket", "file", "minggu", "denah", "tampak", "potongan", "peta", "foto")
        self.tv = ttk.Treeview(k, columns=kol, show="headings", height=5, selectmode="browse")
        self.tv.bind("<Button-1>", self._klik_paket)
        for c, judul, w in (("pilih", "Pilih", 45), ("paket", "Paket / pekerjaan", 260), ("file", "File", 230),
                            ("minggu", "Realisasi", 90), ("denah", "Denah", 55), ("tampak", "Tampak", 60),
                            ("potongan", "Potongan", 70), ("peta", "Peta", 50), ("foto", "Foto dokumentasi", 170)):
            self.tv.heading(c, text=judul)
            self.tv.column(c, width=w, anchor="w" if c in ("paket", "file", "foto") else "center",
                           stretch=c in ("paket", "file", "foto"))
        self.tv.tag_configure("kurang", foreground="#B45F06")
        self.tv.tag_configure("mati", foreground="#A6A6A6")
        self.tv.tag_configure("salah", foreground="#C62828")
        self.tv.pack(fill="x", padx=20, pady=(8, 4))
        self.lbl_fisik = ttk.Label(k, text="", style="Sub.TLabel")
        self.lbl_fisik.pack(anchor="w", padx=20, pady=(0, 14))

        self.v_output = tk.StringVar()  # folder hasil (tab Buat laporan, kartu Pilihan); kosong = LAPORAN PENGAWASAN
        self.v_minggu, self.v_bulan = tk.StringVar(value="terakhir"), tk.StringVar(value="terakhir")
        self.lbl_paket = ttk.Label(k, text="", style="Sub.TLabel")
        self.lbl_paket.pack(anchor="w", padx=20, pady=(0, 14))
        self.paket = []

    # ------------------------------------------------------------ tab 3: buat laporan
    LAPORAN = (("mingguan", "Laporan Mingguan", "Excel + PDF per minggu terpilih: rencana vs realisasi, deviasi, "
                "foto dokumentasi, catatan pengawas."),
               ("bulanan", "Laporan Bulanan", "Excel + PDF per bulan terpilih (rekap 4 minggu)."),
               ("akhir", "Laporan Akhir", "Word + PDF: ringkasan pekerjaan, tabel item & bobot, kurva S."),
               ("ppt_mingguan", "PPT Mingguan", "PowerPoint per minggu terpilih; narasi oleh AI lokal (opsional)."),
               ("ppt_bulanan", "PPT Bulanan", "PowerPoint per bulan terpilih; narasi oleh AI lokal (opsional)."),
               ("lengkap", "Laporan Lengkap", "Semua laporan (TS, bulanan, mingguan, akhir) jadi 1 PDF."))

    def _tab_buat(self, f):
        g = ctk.CTkFrame(f, fg_color="transparent")
        g.pack(fill="x")
        self.tombol = []
        aksi = {"mingguan": lambda: self.laporan("mingguan"), "bulanan": lambda: self.laporan("bulanan"),
                "akhir": lambda: self.laporan("akhir"), "ppt_mingguan": self.ppt_mingguan,
                "ppt_bulanan": self.ppt_bulanan, "lengkap": lambda: self.laporan("lengkap")}
        for i, (key, judul, ket) in enumerate(self.LAPORAN):
            k = ui.Kartu(g)
            k.grid(row=i // 3, column=i % 3, sticky="nsew", padx=5, pady=5)
            ctk.CTkLabel(k, text=judul, font=ui.huruf(15, True), text_color=ui.TEKS, anchor="w").pack(
                fill="x", padx=18, pady=(14, 2))
            ctk.CTkLabel(k, text=ket, font=ui.huruf(12), text_color=ui.REDUP, anchor="w", justify="left",
                         wraplength=300).pack(fill="x", padx=18)
            b = ui.Button(k, text="Buat  →", style="Aksi.TButton", command=aksi[key])
            b.pack(anchor="w", padx=18, pady=(10, 14))
            self.tombol.append(b)
        for c in range(3):
            g.columnconfigure(c, weight=1, uniform="lap")
        bawah = ctk.CTkFrame(f, fg_color="transparent")
        bawah.pack(fill="x", pady=(5, 0))
        ko = ui.Kartu(bawah)
        ko.pack(side="left", fill="both", expand=True, padx=(5, 5))
        ctk.CTkLabel(ko, text="Pilihan", font=ui.huruf(14, True), text_color=ui.TEKS, anchor="w").pack(
            fill="x", padx=18, pady=(14, 4))
        self.v_format = tk.StringVar(value="excel_pdf")
        ff = ttk.Frame(ko)
        ff.pack(anchor="w", padx=18)
        ttk.Label(ff, text="Hasil:").pack(side="left")
        for teks, nilai in (("Excel/Word", "excel"), ("Excel/Word + PDF", "excel_pdf"), ("PDF saja", "pdf")):
            ttk.Radiobutton(ff, text=teks, value=nilai, variable=self.v_format).pack(side="left", padx=(10, 0))
        fo = ttk.Frame(ko)
        fo.pack(fill="x", padx=18, pady=(8, 0))
        ttk.Label(fo, text="Simpan di:").pack(side="left")
        ttk.Entry(fo, textvariable=self.v_output).pack(side="left", fill="x", expand=True, padx=8)
        ttk.Button(fo, text="Pilih…", command=self._pilih_output).pack(side="left")
        ttk.Label(ko, text="Kosong = folder 'LAPORAN PENGAWASAN' di sebelah file laporan fisik.",
                  style="Kecil.TLabel").pack(anchor="w", padx=18)
        bb = ttk.Frame(ko)
        bb.pack(anchor="w", padx=18, pady=(8, 14))
        ttk.Button(bb, text="Buka folder hasil", command=lambda: buka(self.folder_output())).pack(side="left")
        self.b_buka_hasil2 = ttk.Button(bb, text="Buka hasil terakhir", state="disabled",
                                        command=lambda: buka(self.file_terakhir))
        self.b_buka_hasil2.pack(side="left", padx=6)
        fa = ui.Kartu(bawah)
        fa.pack(side="left", fill="both", expand=True, padx=(5, 5))
        ctk.CTkLabel(fa, text="AI lokal (narasi PPT)", font=ui.huruf(14, True), text_color=ui.TEKS,
                     anchor="w").pack(fill="x", padx=18, pady=(14, 4))
        ba = ttk.Frame(fa)
        ba.pack(fill="x", padx=18)
        ttk.Label(ba, text="Model").pack(side="left")
        self.v_model = tk.StringVar()
        self.cb_model = ttk.Combobox(ba, textvariable=self.v_model, values=[TANPA_AI] + MODEL_SARAN, width=26)
        self.cb_model.pack(side="left", padx=6, fill="x", expand=True)
        ttk.Button(ba, text="Cek", width=6, command=self.cek_ollama).pack(side="left")
        self.lbl_ai = ui.Label(fa, text="● memeriksa Ollama…", foreground="#888888")
        self.lbl_ai.pack(anchor="w", padx=18, pady=(6, 2))
        bu = ttk.Frame(fa)
        bu.pack(fill="x", padx=18, pady=(0, 14))
        ttk.Button(bu, text="Unduh model terpilih", command=self.unduh_model).pack(side="left")
        ttk.Label(bu, text="  VRAM 6 GB: qwen3:4b-instruct (±2 dtk/narasi).", style="Kecil.TLabel").pack(side="left")
        self.v_model.trace_add("write", lambda *_: self._status_ai(*getattr(self, "_ai_terakhir", (None, []))))

    def _log(self):
        fl = self.f_log = ui.Kartu(self.utama)
        bar = ctk.CTkFrame(fl, fg_color="transparent")
        bar.pack(fill="x", padx=16, pady=(12, 6))
        ctk.CTkLabel(bar, text="Proses", font=ui.huruf(13, True), text_color=ui.TEKS).pack(side="left")
        self.pb = ttk.Progressbar(bar, mode="indeterminate", length=260)
        self.pb.pack(side="left", padx=14)
        ttk.Button(bar, text="Bersihkan", command=lambda: self.log.delete("1.0", "end")).pack(side="right")
        self.b_buka_hasil = ttk.Button(bar, text="Buka hasil terakhir", state="disabled",
                                       command=lambda: buka(self.file_terakhir))
        self.b_buka_hasil.pack(side="right", padx=6)
        self.b_stop = ttk.Button(bar, text="Hentikan", state="disabled", command=self.hentikan)
        self.b_stop.pack(side="right")
        self.log = ctk.CTkTextbox(fl, height=120, font=ctk.CTkFont(family="Consolas", size=12), wrap="word",
                                  fg_color=("#F8FAFC", "#12151C"), text_color=ui.TEKS, corner_radius=10,
                                  border_width=0)
        self.log.pack(fill="both", expand=True, padx=16, pady=(0, 14))
        for tag, warna in (("err", "#D92D20"), ("ok", "#039855"), ("info", ui.warna(ui.AKSEN)), ("warn", "#DC6803")):
            self.log.tag_config(tag, foreground=warna)

    # ------------------------------------------------------------ data awal
    # ------------------------------------------------------------ proyek
    @property
    def dir_proyek(self):
        return os.path.join(PROYEK_DIR, self.cfg.get("proyek_aktif", ""))

    def _siapkan_proyek(self):
        """Pastikan ada proyek aktif; versi lama dipindah ke 'Proyek 1'. Isian proyek dimuat ke self.cfg."""
        try:
            ada = daftar_proyek()
            pid = self.cfg.get("proyek_aktif")
            if not ada:
                pid = pindah_ke_proyek(self.cfg)
            elif pid not in {x["id"] for x in ada}:
                pid = ada[0]["id"]
            for k in KUNCI_PROYEK:  # sisa versi lama di konfigurasi umum: isian proyek yang berlaku
                self.cfg.pop(k, None)
            self.cfg["proyek_aktif"] = pid
            self.cfg.update({k: v for k, v in baca_proyek(pid).items() if k in KUNCI_PROYEK})
        except Exception as e:  # noqa: BLE001
            print("proyek:", e)

    def _bar_proyek(self, hp):
        k = ui.Kartu(hp)
        k.pack(fill="x", padx=24, pady=(4, 6))
        b = ctk.CTkFrame(k, fg_color="transparent")
        b.pack(fill="x", padx=16, pady=10)
        ctk.CTkLabel(b, text="Proyek", font=ui.huruf(12), text_color=ui.REDUP).pack(side="left")
        self.lbl_proyek = ctk.CTkLabel(b, text="", font=ui.huruf(13, True), text_color=ui.TEKS, anchor="w")
        self.lbl_proyek.pack(side="left", padx=(8, 12))
        self.lbl_proyek2 = ctk.CTkLabel(b, text="", font=ui.huruf(12), text_color=ui.REDUP, anchor="w")
        self.lbl_proyek2.pack(side="left", fill="x", expand=True)
        for teks, cmd, gaya in (("Ganti nama…", self._ganti_nama_proyek, "TButton"),
                                ("Buka proyek…", self._dialog_proyek, "TButton"),
                                ("+ Proyek baru…", self._proyek_baru, "Aksi.TButton")):
            ttk.Button(b, text=teks, command=cmd, style=gaya).pack(side="right", padx=(6, 0))
        self._label_proyek()

    def _label_proyek(self):
        if not hasattr(self, "lbl_proyek"):
            return
        d = baca_proyek(self.cfg.get("proyek_aktif", ""))
        r = self.cfg.get("riwayat") or {}
        self.lbl_proyek.configure(text=d.get("nama") or "—")
        n = len(self.cfg.get("fisik_file") or [])
        self.lbl_proyek2.configure(text=f"{n} file laporan fisik" + (
            f"   •   terakhir: {r['laporan']} ({r.get('waktu', '')})" if r.get("laporan") else "   •   belum ada laporan"))

    def _simpan_proyek(self):
        pid = self.cfg.get("proyek_aktif")
        if not pid:
            return
        d = baca_proyek(pid)
        for k in KUNCI_PROYEK:
            d.pop(k, None)
        d.update({k: self.cfg[k] for k in KUNCI_PROYEK if k in self.cfg})
        d["diubah"] = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
        d.setdefault("nama", pid)
        tulis_proyek(pid, d)

    def _ganti_proyek(self, pid):
        if self.proses:
            messagebox.showwarning("Proyek", "Proses masih berjalan. Tunggu selesai dulu.")
            return False
        if pid != self.cfg.get("proyek_aktif"):
            self._simpan()
            for k in KUNCI_PROYEK:
                self.cfg.pop(k, None)
            self.cfg["proyek_aktif"] = pid
            self.cfg.update({k: v for k, v in baca_proyek(pid).items() if k in KUNCI_PROYEK})
            self.cfg.setdefault("fisik_file", [])
        self._muat_awal()
        self._simpan()
        self._label_proyek()
        self.nb.select(2 if self.paket and self._kontrak_terisi() else (0 if not self.paket else 1))
        self._tulis(f"Proyek dibuka: {baca_proyek(pid).get('nama', pid)}\n", "info")
        return True

    def _tanya_nama(self, judul, awal="", parent=None):
        d = ctk.CTkInputDialog(title=judul, text="Nama proyek (mis. nama paket / lokasi pengawasan):")
        try:
            d.transient(parent or self)
        except Exception:  # noqa: BLE001
            pass
        if awal:
            d.after(200, lambda: (d._entry.insert(0, awal), d._entry.select_range(0, "end")))
        nama = d.get_input()
        return " ".join((nama or "").split())

    def _proyek_baru(self, parent=None):
        nama = self._tanya_nama("Proyek baru", parent=parent)
        if not nama:
            return None
        salin = messagebox.askyesno(
            "Proyek baru", "Salin data kontrak pengawasan, logo & tanda tangan dari proyek yang sedang dibuka?\n\n"
            "Ya = salin (konsultan sama, paket baru)\nTidak = mulai kosong", parent=parent or self)
        isi = {}
        if salin:
            self._simpan()
            isi = {k: self.cfg[k] for k in ("kontrak", "logo", "catatan", "kendala", "format", "output")
                   if k in self.cfg}
        pid = proyek_baru(nama, isi)  # logo: path yang sama (file tidak disalin)
        if salin:
            for nm in (bl.FORM_KONTRAK, "konfigurasi_laporan.json"):
                if os.path.isfile(os.path.join(self.dir_proyek, nm)):
                    shutil.copyfile(os.path.join(self.dir_proyek, nm), os.path.join(PROYEK_DIR, pid, nm))
        self._ganti_proyek(pid)
        self.nb.select(0)
        return pid

    def _ganti_nama_proyek(self, pid=None, parent=None):
        pid = pid or self.cfg.get("proyek_aktif")
        d = baca_proyek(pid)
        nama = self._tanya_nama("Ganti nama proyek", d.get("nama", ""), parent=parent)
        if not nama:
            return False
        if pid == self.cfg.get("proyek_aktif"):
            self._simpan()
            d = baca_proyek(pid)
        d["nama"] = nama
        tulis_proyek(pid, d)
        self._label_proyek()
        return True

    def _hapus_proyek(self, pid, parent=None):
        d = baca_proyek(pid)
        if pid == self.cfg.get("proyek_aktif"):
            messagebox.showwarning("Hapus proyek", "Proyek yang sedang dibuka tidak bisa dihapus. Buka proyek lain "
                                   "dulu.", parent=parent or self)
            return False
        if not messagebox.askyesno("Hapus proyek", f"Hapus proyek '{d.get('nama', pid)}'?\n\nYang dihapus hanya data proyek "
                                   "di aplikasi (isian kontrak, daftar file, pilihan gambar/foto, riwayat). File "
                                   "laporan fisik, hasil laporan, logo & foto TIDAK dihapus.", icon="warning", parent=parent or self):
            return False
        shutil.rmtree(os.path.join(PROYEK_DIR, pid), ignore_errors=True)
        return True

    def _dialog_proyek(self):
        d = ui.Jendela(self)
        d.title("Buka proyek")
        d.transient(self)
        d.geometry("1100x560")
        f = ttk.Frame(d, padding=12)
        f.pack(fill="both", expand=True)
        ttk.Label(f, text="Pilih proyek lalu klik Buka (atau klik dua kali). Tiap proyek mengingat data kontrak, "
                          "lokasi file (laporan fisik, logo, ilustrasi, foto) & laporan terakhir.",
                  style="Kecil.TLabel").pack(anchor="w")
        tv = ttk.Treeview(f, columns=("nama", "file", "terakhir", "diubah"), show="headings", height=10,
                          selectmode="browse", style="Besar.Treeview")
        for c, judul, w in (("nama", "Proyek", 420), ("file", "File fisik", 100),
                            ("terakhir", "Laporan terakhir", 320), ("diubah", "Diubah", 170)):
            tv.heading(c, text=judul)
            tv.column(c, width=w, anchor="center" if c == "file" else "w", stretch=c in ("nama", "terakhir"))
        bar = ttk.Frame(f)
        bar.pack(side="bottom", fill="x")
        tv.pack(fill="both", expand=True, pady=8)

        def isi():
            tv.delete(*tv.get_children())
            for x in daftar_proyek():
                aktif = x["id"] == self.cfg.get("proyek_aktif")
                tv.insert("", "end", iid=x["id"], values=(("● " if aktif else "") + x["nama"], x["n_file"],
                                                          x["terakhir"] or "—", x["diubah"]))
            if self.cfg.get("proyek_aktif") and tv.exists(self.cfg["proyek_aktif"]):
                tv.selection_set(self.cfg["proyek_aktif"])

        def pilih():
            sel = tv.selection()
            return sel[0] if sel else None

        def buka_():
            pid = pilih()
            if pid and self._ganti_proyek(pid):
                d.destroy()

        def baru():
            d.destroy()
            self._proyek_baru()

        def ganti():
            pid = pilih()
            if pid and self._ganti_nama_proyek(pid, parent=d):
                isi()

        def hapus():
            pid = pilih()
            if pid and self._hapus_proyek(pid, parent=d):
                isi()

        tv.bind("<Double-1>", lambda e: buka_())
        ttk.Button(bar, text="Hapus…", command=hapus).pack(side="left")
        ttk.Button(bar, text="Ganti nama…", command=ganti).pack(side="left", padx=6)
        ttk.Button(bar, text="Buka", style="Aksi.TButton", command=buka_).pack(side="right")
        ttk.Button(bar, text="+ Proyek baru…", command=baru).pack(side="right", padx=6)
        isi()

    def _gambar_paket(self, path):
        """Isian rujukan gambar proyek untuk satu file fisik: {'ilustrasi': {key: path}, 'foto': {k: {slot: path}}}."""
        return self.cfg.setdefault("gambar", {}).setdefault(path, {"ilustrasi": {}, "foto": {}})

    def _rujukan(self):
        """Pasang path gambar proyek (logo, ilustrasi, foto) ke pencarian gambar script."""
        bl.pasang_rujukan(self.dir_proyek, {"logo": {k: v.get().strip() for k, v in self.v_logo.items()}
                                            if hasattr(self, "v_logo") else self.cfg.get("logo"),
                                            "gambar": self.cfg.get("gambar")})

    def _catat_riwayat(self, teks):
        self.cfg["riwayat"] = {"laporan": teks, "waktu": dt.datetime.now().strftime("%d/%m/%Y %H:%M")}
        self._simpan()
        self._label_proyek()

    def _muat_awal(self):
        c = self.cfg
        k = c.get("kontrak")
        if not k:  # pertama kali: ambil dari form bawaan app
            k = self._baca_form(os.path.join(SKILL_DIR, bl.FORM_KONTRAK))
        for key, v in self.v_k.items():
            v.set(k.get(key, ""))
        logo = c.get("logo") or {}
        for _, key, _ in LOGO:
            p = logo.get(key) or bl.cari_gambar(os.path.join(SKILL_DIR, "src"), key) or ""
            self.v_logo[key].set(p)
        konf = {}
        try:
            with open(os.path.join(SKILL_DIR, "konfigurasi_laporan.json"), encoding="utf-8") as f:
                konf = json.load(f)
        except Exception:
            pass
        self.v_catatan.set(c.get("catatan", (konf.get("catatan_mingguan") or {}).get("default", "")))
        self.t_kendala.delete("1.0", "end")
        self.t_kendala.insert("1.0", "\n".join(c.get("kendala", konf.get("kendala") or [])))
        self.v_fisik.set(c.get("fisik") or (FISIK_DEFAULT if os.path.isdir(FISIK_DEFAULT) else ""))
        if "fisik_file" not in c and self.v_fisik.get().strip():  # pindah dari pilihan folder (versi lama)
            try:
                proyek, base = bl.lokasi_data(self.v_fisik.get().strip())
                c["fisik_file"] = [{"path": x["data"], "dipilih": True}
                                   for x in bl.cari_paket(proyek, "LAPORAN FISIK.xlsx", None, base)
                                   if os.path.exists(x["data"]) and bl.adalah_laporan_fisik(x["data"])]
            except Exception:  # noqa: BLE001
                c["fisik_file"] = []
        self.v_output.set(c.get("output", ""))
        self.v_fisik2.set(c.get("fisik2") or self.v_fisik.get())
        self.v_out2.set(c.get("output2", ""))
        self.v_model.set(c.get("model", MODEL_SARAN[0]))
        self.v_minggu.set(str(c.get("periode_minggu", "terakhir")))
        self.v_bulan.set(str(c.get("periode_bulan", "terakhir")))
        self.v_format.set(c.get("format") or ("excel" if c.get("tanpa_pdf") else "excel_pdf"))
        self.v_mode.set(c.get("mode_paket") or ("banyak" if sum(x.get("dipilih", True)
                                                                 for x in c.get("fisik_file", [])) > 1 else "satu"))
        self._muat_paket()

    def _baca_form(self, path):
        if not path or not os.path.exists(path):
            return {}
        isian = bl.baca_kontrak_dokumen(path) if path.lower().endswith((".docx", ".xlsx", ".xlsm")) else \
            bl.baca_form_kontrak(path)
        label_ke_key = {lbl.upper(): key for lbl, key, _ in FIELD_KONTRAK}
        label_ke_key["NILAI SPK"] = "nilai_spk"  # form versi lama
        return {label_ke_key[lab]: v for lab, v in isian.items() if lab in label_ke_key}

    def _kontrak_terisi(self):
        return bool(self.v_k["pekerjaan"].get().strip() and self.v_k["konsultan"].get().strip())

    # ------------------------------------------------------------ tab 1
    def impor_kontrak(self):
        p = filedialog.askopenfilename(title="Pilih dokumen data kontrak (Word / Excel / teks)",
                                       filetypes=[("Data kontrak", "*.docx *.xlsx *.xlsm *.txt"),
                                                  ("Word", "*.docx"), ("Excel", "*.xlsx *.xlsm"), ("Teks", "*.txt")])
        if not p:
            return
        k = self._baca_form(p)
        if not k:
            messagebox.showwarning("Impor", "Tidak ada isian kontrak yang dikenali di file itu.")
            return
        for key, v in self.v_k.items():
            if key in k:
                v.set(k[key])
        self._tulis(f"Data kontrak diimpor dari {p} ({len(k)} isian). Periksa lalu klik Simpan.\n", "info")

    def pilih_logo(self, key):
        awal = os.path.dirname(self.v_logo[key].get()) or os.path.expanduser("~")
        p = filedialog.askopenfilename(title=f"Pilih gambar {key}", initialdir=awal if os.path.isdir(awal) else None,
                                       filetypes=[("Gambar", "*.png *.jpg *.jpeg *.bmp *.gif"), ("Semua", "*.*")])
        if p:
            self.v_logo[key].set(os.path.normpath(p))

    def _pratinjau(self, key):
        lbl, p = self.lbl_thumb[key], self.v_logo[key].get().strip()
        if not p or not os.path.exists(p):
            lbl.configure(image="", text=" belum dipilih " if not p else " file tidak ditemukan ", fg="#B45F06")
            return
        if not (Image and ImageTk):
            lbl.configure(image="", text=" " + os.path.basename(p) + " ", fg="#2E7D32")
            return
        try:
            with Image.open(p) as im:
                im = im.convert("RGBA")
                im.thumbnail((130, 42))
                dasar = Image.new("RGBA", im.size, (255, 255, 255, 255))
                dasar.alpha_composite(im)
                foto = ImageTk.PhotoImage(dasar.convert("RGB"))
            self._thumb[key] = foto
            lbl.configure(image=foto, text="")
        except Exception:
            lbl.configure(image="", text=" bukan file gambar ", fg="#C62828")

    # ------------------------------------------------------------ tab 2: ilustrasi per paket
    def _paket_gbr(self):
        """Paket (dict self.paket) yang dipilih di kotak Ilustrasi tab 2."""
        nama = self.v_paket_gbr.get()
        for p in self.paket:
            if p["ada"] and self._nama_paket_gbr(p) == nama:
                return p
        return None

    def _nama_paket_gbr(self, p):
        return f"{p['label'] or os.path.splitext(os.path.basename(p['path']))[0]}  —  {os.path.basename(p['path'])}"

    def _isi_paket_gbr(self):
        if not hasattr(self, "cb_paket_gbr"):
            return
        nama = [self._nama_paket_gbr(p) for p in self.paket if p["ada"]]
        self.cb_paket_gbr.configure(values=nama)
        if self.v_paket_gbr.get() not in nama:
            pilih = [self._nama_paket_gbr(p) for p in self.paket if p["ada"] and p["dipilih"]]
            self.v_paket_gbr.set((pilih or nama or [""])[0])
        self._tampil_ilustrasi()

    def _tampil_ilustrasi(self):
        for w in self.grid_gbr.winfo_children():
            w.destroy()
        self._thumb_gbr = []
        p = self._paket_gbr()
        if not p:
            ttk.Label(self.grid_gbr, text="Tambah file laporan fisik di tab 1 dulu.", style="Kecil.TLabel").pack(
                anchor="w")
            return
        folders = [f_ for f_ in bl.paket_dari_file([p["path"]], data_app=self.dir_proyek)[0]["src"] if f_]
        W, H = 96, 68
        for i, (key, judul) in enumerate(GAMBAR_PAKET):
            sel = ttk.Frame(self.grid_gbr)
            sel.grid(row=i // 2, column=i % 2, padx=4, pady=2, sticky="n")
            g = bl.cari_gambar_di(folders, key)
            kotak = None
            if g and Image and ImageTk:
                try:
                    with Image.open(g) as im:
                        im = im.convert("RGB")
                        im.thumbnail((W, H))
                        ph = ImageTk.PhotoImage(im)
                    self._thumb_gbr.append(ph)
                    kotak = tk.Label(sel, image=ph, bd=1, relief="solid", cursor="hand2", width=W, height=H,
                                     bg="white")
                except Exception:  # noqa: BLE001
                    kotak = None
            if kotak is None:
                kotak = tk.Label(sel, text=("✔ ada\n" if g else "") + f"{judul}\nklik untuk\nmemilih", bd=2,
                                 relief="groove", fg="#7A7A7A", bg="#F3F4F6", cursor="hand2", width=11, height=4,
                                 font=("Segoe UI", 8))
            kotak.pack()
            kotak.bind("<Button-1>", lambda e, k=key, j=judul: self._pilih_ilustrasi(k, j))
            bar = ttk.Frame(sel)
            bar.pack(fill="x")
            ttk.Label(bar, text=judul, style="Kecil.TLabel").pack(side="left")
            if g and (self.cfg.get("gambar", {}).get(p["path"], {}).get("ilustrasi") or {}).get(key):
                ttk.Button(bar, text="✕", width=3, command=lambda k=key, j=judul: self._hapus_ilustrasi(k, j)).pack(
                    side="right")

    def _pilih_ilustrasi(self, key, judul):
        p = self._paket_gbr()
        if not p:
            return
        f = filedialog.askopenfilename(title=f"Pilih gambar {judul} — {p['label'] or os.path.basename(p['path'])}",
                                       filetypes=[("Gambar", "*.png *.jpg *.jpeg *.bmp")])
        if not f:
            return
        self._gambar_paket(p["path"]).setdefault("ilustrasi", {})[key] = os.path.normpath(f)
        self._simpan()
        self._muat_paket()

    def _hapus_ilustrasi(self, key, judul):
        p = self._paket_gbr()
        if not p or not messagebox.askyesno("Ilustrasi", f"Lepas gambar {judul} dari paket ini?\n(File gambarnya "
                                            "tidak dihapus.)"):
            return
        self._gambar_paket(p["path"]).setdefault("ilustrasi", {}).pop(key, None)
        self._simpan()
        self._muat_paket()

    def simpan_data(self, diam=False):
        """Tulis isian tab 1 ke folder data app: form kontrak, konfigurasi, src/ (logo)."""
        for key in ("tgl_spk",):
            tgl = self.v_k[key].get().strip()
            if tgl and bl.parse_tgl(tgl) is None:
                messagebox.showerror("Tanggal SPK", f"Tanggal SPK tidak dikenali: '{tgl}'.\nTulis seperti: 05 Juni 2026")
                self.nb.select(1)
                return False
        dp = self.dir_proyek
        os.makedirs(dp, exist_ok=True)
        baris = [f"{lbl:<25}: {' '.join(self.v_k[key].get().split())}" for lbl, key, _ in FIELD_KONTRAK]
        with open(os.path.join(dp, bl.FORM_KONTRAK), "w", encoding="utf-8") as f:
            f.write("# Dibuat otomatis oleh GUI Laporan Pengawasan. Ubah lewat GUI (tab Data kontrak & logo).\n\n"
                    + "\n".join(baris) + "\n")
        konf = {}
        for p in (os.path.join(dp, "konfigurasi_laporan.json"), os.path.join(SKILL_DIR, "konfigurasi_laporan.json")):
            try:
                with open(p, encoding="utf-8") as f:
                    konf = json.load(f)
                break
            except Exception:
                continue
        konf.setdefault("catatan_mingguan", {})
        konf["catatan_mingguan"]["default"] = self.v_catatan.get().strip()
        konf["kendala"] = [x.strip() for x in self.t_kendala.get("1.0", "end").splitlines() if x.strip()]
        with open(os.path.join(dp, "konfigurasi_laporan.json"), "w", encoding="utf-8") as f:
            json.dump(konf, f, ensure_ascii=False, indent=2)
        kurang = []
        for lbl, key, _ in LOGO:  # logo / ttd: hanya path-nya yang disimpan (file asli dipakai langsung)
            p = self.v_logo[key].get().strip()
            if not (p and os.path.exists(p)):
                kurang.append(lbl.lower())
        self._simpan()
        if not diam:
            self._tulis("Data kontrak, catatan & logo disimpan.\n", "ok")
        if kurang:
            self._tulis("Perhatian: belum ada " + ", ".join(kurang) + " (bagian itu dikosongkan di laporan).\n", "warn")
        if not self._kontrak_terisi():
            self._tulis("Perhatian: Pekerjaan / Konsultan Pengawas belum diisi; diambil dari laporan fisik.\n", "warn")
        return True

    # ------------------------------------------------------------ tab 2
    def pilih_folder(self, var, judul):
        awal = var.get() or self.v_fisik.get() or os.path.expanduser("~")
        if not os.path.isdir(awal):
            awal = os.path.dirname(awal)
        p = filedialog.askdirectory(title=f"Pilih {judul.lower()}", initialdir=awal if os.path.isdir(awal) else None)
        if p:
            var.set(os.path.normpath(p))

    def _tambah_file(self):
        awal = self.paket[-1]["path"] if self.paket else (self.v_fisik2.get().strip() or os.path.expanduser("~"))
        awal = awal if os.path.isdir(awal) else os.path.dirname(awal)
        pilih = filedialog.askopenfilenames(title="Pilih file laporan fisik", filetypes=[("Excel", "*.xlsx *.xlsm")],
                                            initialdir=awal if os.path.isdir(awal) else None)
        ada = {os.path.normcase(p["path"]) for p in self.paket}
        salah = []
        for p in pilih:
            p = os.path.normpath(p)
            if os.path.normcase(p) in ada:
                continue
            if not bl.adalah_laporan_fisik(p):
                salah.append(os.path.basename(p))
                continue
            if self.v_mode.get() == "satu":  # mode satu paket: file baru jadi pilihan satu-satunya
                for x in self.cfg.get("fisik_file", []):
                    x["dipilih"] = False
            self.cfg.setdefault("fisik_file", []).append({"path": p, "dipilih": True})
        if salah:
            messagebox.showwarning("Laporan fisik", "Bukan laporan fisik (tidak ada sheet Laporan Mingguan), "
                                   "tidak ditambahkan:\n\n" + "\n".join(salah))
        self._muat_paket()

    def _hapus_file(self):
        sel = self.tv.selection()
        if not sel:
            messagebox.showinfo("Laporan fisik", "Klik dulu baris file yang mau dihapus dari daftar.")
            return
        p = self.paket[int(sel[0])]["path"]
        self.cfg["fisik_file"] = [x for x in self.cfg.get("fisik_file", []) if x["path"] != p]
        self.cfg.get("gambar", {}).pop(p, None)
        self._muat_paket()

    def _muat_paket(self):
        """Daftar file laporan fisik (cfg 'fisik_file') -> tabel paket + kelengkapan gambar & foto."""
        daftar = self.cfg.setdefault("fisik_file", [])
        self._rujukan()
        self.paket = []
        self.tv.delete(*self.tv.get_children())
        kurang = 0
        for i, x in enumerate(daftar):
            p = {"path": x["path"], "dipilih": x.get("dipilih", True), "label": bl._label_file(x["path"]),
                 "ada": os.path.exists(x["path"]), "gambar": {k: False for k, _ in GAMBAR_PAKET}, "minggu": [],
                 "n_foto": 0, "n_real": None, "kontrak": {}}
            if p["ada"]:
                try:
                    import jadwal as jd
                    p["kontrak"] = jd.data_database(x["path"])
                except Exception:  # noqa: BLE001
                    pass
                folders = [f_ for f_ in bl.paket_dari_file([x["path"]], data_app=self.dir_proyek)[0]["src"] if f_]
                p["gambar"] = {k: bool(bl.cari_gambar_di(folders, k)) for k, _ in GAMBAR_PAKET}
                for kk in range(1, len(bl.ROMAWI)):
                    ft = bl.foto_minggu(folders, kk)
                    if ft:
                        p["minggu"].append(kk)
                        p["n_foto"] += len(ft)
                try:
                    import laporan_fisik as lf
                    p["n_real"] = len(lf.minggu_tersedia(x["path"]))
                except Exception:  # noqa: BLE001
                    pass
            self.paket.append(p)
            g = p["gambar"]
            foto = f"minggu {rentang(p['minggu'])} ({p['n_foto']} foto)" if p["minggu"] else "belum ada"
            lengkap = p["ada"] and g["1_denah"] and g["peta_lokasi"] and p["minggu"]
            kurang += not lengkap
            self.tv.insert("", "end", iid=str(i), values=(
                "☑" if p["dipilih"] else "☐", p["label"], os.path.basename(x["path"]) if p["ada"] else
                "⚠ file tidak ada", f"{p['n_real']} minggu" if p["n_real"] is not None else "—",
                *("✔" if g[kk] else "—" for kk, _ in GAMBAR_PAKET), foto))
            self._warnai(i, lengkap)
        if not daftar:
            t = "Belum ada file. Klik '+ Tambah file…' lalu pilih Excel laporan fisik (hasil menu Laporan Fisik)."
        else:
            t = (f"{len(daftar)} file. Hasil disimpan di: {self.folder_output()}"
                 + (f"   •   {kurang} paket belum lengkap gambar/foto (boleh menyusul)" if kurang else ""))
        self.lbl_fisik.configure(text=t)
        self._ingat_pilihan()
        self._isi_paket_gbr()
        self._label_proyek()

    def _proyek_berubah(self):  # nama lama (dipanggil dari tempat lain)
        self._muat_paket()

    def _warnai(self, i, lengkap=None):
        p = self.paket[i]
        if lengkap is None:
            lengkap = p["ada"] and p["gambar"]["1_denah"] and p["gambar"]["peta_lokasi"] and p["minggu"]
        tag = ("salah",) if not p["ada"] else ("mati",) if not p["dipilih"] else (() if lengkap else ("kurang",))
        self.tv.item(str(i), tags=tag)
        self.tv.set(str(i), "pilih", "☑" if p["dipilih"] else "☐")

    def _klik_paket(self, ev):
        iid = self.tv.identify_row(ev.y)
        if iid and self.tv.identify_column(ev.x) == "#1":  # kolom Pilih: centang / batal
            p = self.paket[int(iid)]
            p["dipilih"] = not p["dipilih"]
            if p["dipilih"] and self.v_mode.get() == "satu":  # satu paket: yang lain dilepas
                for j, q in enumerate(self.paket):
                    if j != int(iid) and q["dipilih"]:
                        q["dipilih"] = False
                        self._warnai(j)
            self._warnai(int(iid))
            self._ingat_pilihan()
        elif iid and self.tv.identify_column(ev.x) in ("#5", "#6", "#7", "#8") and self.paket[int(iid)]["ada"]:
            self.v_paket_gbr.set(self._nama_paket_gbr(self.paket[int(iid)]))  # gambar paket: ke tab 2
            self._tampil_ilustrasi()
            self.nb.select(1)

    def _ganti_mode(self):
        self.cfg["mode_paket"] = self.v_mode.get()
        if self.v_mode.get() == "satu":
            pilih = [i for i, p in enumerate(self.paket) if p["dipilih"]]
            for i in pilih[1:]:
                self.paket[i]["dipilih"] = False
                self._warnai(i)
        self._ingat_pilihan()

    def _pilih_semua(self, ya):
        for i, p in enumerate(self.paket):
            p["dipilih"] = ya
            self._warnai(i)
        self._ingat_pilihan()

    def _ingat_pilihan(self):
        for p, x in zip(self.paket, self.cfg.get("fisik_file", [])):
            x["dipilih"] = p["dipilih"]
        if hasattr(self, "tv_kon"):  # tab 2: data kontraktor fisik dari laporan fisik terpilih
            self.tv_kon.delete(*self.tv_kon.get_children())
            for p in self.paket:
                if not (p["dipilih"] and p["ada"]):
                    continue
                k = p["kontrak"]
                tgl = k.get("tglspk")
                nilai = k.get("nilaispk")
                self.tv_kon.insert("", "end", values=(
                    p["label"], k.get("kontraktor") or "", k.get("nospk") or "",
                    bl.tgl_id(tgl) if hasattr(tgl, "year") else (tgl or ""),
                    f"Rp {nilai:,.0f}".replace(",", ".") if isinstance(nilai, (int, float)) else (nilai or ""),
                    f"{k.get('waktu')} hari" if k.get("waktu") else ""))
        n = sum(p["dipilih"] and p["ada"] for p in self.paket)
        self.lbl_paket.configure(text=f"Paket terpilih: {n} dari {len(self.paket)}"
                                 + ("" if n else "  — tambah / centang minimal 1 file laporan fisik"),
                                 foreground="#595959" if n else "#C62828")

    def paket_terpilih(self):
        return [p["path"] for p in self.paket if p["dipilih"] and p["ada"]]

    def _pilih_output(self):
        d = filedialog.askdirectory(parent=self, title="Folder tempat menyimpan hasil laporan pengawasan",
                                    initialdir=self.folder_output() or None)
        if d:
            self.v_output.set(d)

    def folder_output(self):
        out = self.v_output.get().strip()
        if out:
            return out
        f = self.paket_terpilih() or [p["path"] for p in self.paket]
        return os.path.join(os.path.dirname(f[0]), "LAPORAN PENGAWASAN") if f else ""

    # ------------------------------------------------------------ tab 3
    def cek_ollama(self):
        def kerja():
            try:
                with urllib.request.urlopen(OLLAMA_URL + "/api/tags", timeout=3) as r:
                    model = sorted(m["name"] for m in json.loads(r.read())["models"])
                self.q.put(("ai", True, model))
            except Exception:
                self.q.put(("ai", False, []))
        threading.Thread(target=kerja, daemon=True).start()

    def _status_ai(self, aktif, model):
        if aktif is None:
            return
        self._ai_terakhir = (aktif, model)
        self.cb_model["values"] = [TANPA_AI] + model + [m for m in MODEL_SARAN if m not in model]
        pilih = self.v_model.get()
        if pilih == TANPA_AI:
            self.lbl_ai.configure(text="● Narasi memakai kalimat baku (tanpa AI)", fg="#595959")
        elif aktif:
            ada = pilih in model or f"{pilih}:latest" in model
            self.lbl_ai.configure(text=f"● Ollama aktif — {len(model)} model terpasang"
                                       + ("" if ada else f"  (model '{pilih}' belum diunduh)"),
                                  fg="#2E7D32" if ada else "#E08A00")
        else:
            self.lbl_ai.configure(text="● Ollama tidak aktif — buka aplikasi Ollama, atau pilih Tanpa AI", fg="#C62828")

    def unduh_model(self):
        m = self.v_model.get().strip()
        if not m or m == TANPA_AI:
            messagebox.showinfo("Model", "Pilih/ketik nama model dulu, mis. qwen3:4b-instruct")
            return
        exe = "ollama"
        if IS_WIN:
            kand = os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs", "Ollama", "ollama.exe")
            if os.path.exists(kand):
                exe = kand
        self.jalankan(["pull", m], f"Unduh model {m}", exe=exe)

    # ------------------------------------------------------------ aksi
    def _siap(self):
        if self.v_mode.get() == "satu" and len(self.paket_terpilih()) > 1:
            messagebox.showerror("Laporan fisik", "Mode 'Satu paket': centang satu file saja, atau pilih mode "
                                 "'Banyak lokasi / kontraktor'.")
            self.nb.select(0)
            return False
        if not self.paket_terpilih():
            messagebox.showerror("Laporan fisik", "Tambah / centang minimal satu file laporan fisik di tab "
                                 "'1. Sumber laporan fisik'.")
            self.nb.select(0)
            return False
        return self.simpan_data(diam=True)

    def _arg(self):
        a = ["--data-app", self.dir_proyek]
        for p in self.paket_terpilih():
            a += ["--file", p]
        return a

    def _tersedia(self, jenis):
        """[(nomor, label)] minggu / bulan yang punya realisasi pada file laporan fisik terpilih (gabungan)."""
        hasil = {}
        self._mg_bulan = {}
        self.configure(cursor="watch")
        self.update_idletasks()
        try:
            for path in self.paket_terpilih():
                try:
                    d = bl.hitung(bl.baca_laporan_fisik(path), dict(bl.KONFIG_DEFAULT))
                except Exception as e:  # noqa: BLE001
                    messagebox.showerror("Periode", f"Gagal membaca {os.path.basename(path)}:\n{e}")
                    return []
                n = len(d["real"])
                if jenis == "mingguan":
                    for k in range(1, n + 1):
                        w = d["minggu"][k - 1]
                        hasil.setdefault(k, f"Minggu ke-{bl.ROMAWI[k]}   {bl.periode(w['mulai'], w['sampai'])}"
                                            f"   — realisasi {d['real'][k - 1]['total']:.3f}%".replace(".", ","))
                else:
                    for b, info, _, real in bl.minggu_per_bulan(d, n):
                        self._mg_bulan.setdefault(b, set()).update(i + 1 for i in real)
                        hasil.setdefault(b, f"Bulan ke-{bl.ROMAWI[b]}   {bl.periode(info['mulai'], info['sampai'])}"
                                            f"   — minggu {real[0] + 1}–{real[-1] + 1}")
        finally:
            self.configure(cursor="")
        return sorted(hasil.items())

    def _pilih_periode(self, jenis, lanjut):
        """Dialog centang minggu / bulan yang dibuat; lanjut(spec '1,3,5') dipanggil bila OK."""
        daftar = self._tersedia(jenis)
        if not daftar:
            messagebox.showwarning("Periode", f"Belum ada {'minggu' if jenis == 'mingguan' else 'bulan'} dengan "
                                   "realisasi di laporan fisik terpilih.")
            return
        nama = "minggu" if jenis == "mingguan" else "bulan"
        d = ui.Jendela(self)
        d.title(f"Pilih {nama} yang dibuat")
        d.transient(self)
        f = ttk.Frame(d, padding=12)
        f.pack(fill="both", expand=True)
        ttk.Label(f, text=f"Centang {nama} yang dibuat laporannya:", font=("Segoe UI", 10, "bold"),
                  foreground="#1F3864").pack(anchor="w")
        lalu = set(str(self.cfg.get(f"pilih_{jenis}", "")).split(","))
        v = {}
        kotak = ctk.CTkScrollableFrame(f, fg_color="transparent", height=min(360, 34 * len(daftar) + 10), width=720)
        kotak.pack(fill="both", expand=True, pady=6)
        lbl_foto = {}

        def minggu_dari(no):
            return [no] if jenis == "mingguan" else sorted(self._mg_bulan.get(no, ()))

        def hitung_foto():
            for no, w in lbl_foto.items():
                try:
                    n = sum(len(bl.foto_slot([bl.folder_paket(self.dir_proyek, p), bl.folder_foto_file(p)], k))
                            for p in self.paket_terpilih() for k in minggu_dari(no))
                    w.configure(text=f"{n} foto" if n else "belum ada foto",
                                foreground="#2E7D32" if n else "#B00020")
                except Exception:  # noqa: BLE001
                    pass

        def buka_foto(no, tombol):
            mg = minggu_dari(no)
            files = [x for x in self.paket if x["ada"] and x["path"] in self.paket_terpilih()]
            if not files:
                return

            def buka(x):
                JendelaFoto(self, x["path"], x["label"], minggu_awal=mg[0] if mg else None, saat_ubah=hitung_foto,
                            parent=d)
            if len(files) == 1:
                buka(files[0])
                return
            menu = tk.Menu(d, tearoff=0)
            for x in files:
                menu.add_command(label=x["label"] or os.path.basename(x["path"]), command=lambda x=x: buka(x))
            menu.tk_popup(tombol.winfo_rootx(), tombol.winfo_rooty() + tombol.winfo_height())

        for no, lbl in daftar:
            v[no] = tk.BooleanVar(value=(str(no) in lalu) if lalu - {""} else no == daftar[-1][0])
            baris = ttk.Frame(kotak)
            baris.pack(fill="x", pady=1)
            ttk.Checkbutton(baris, text=lbl, variable=v[no]).pack(side="left")
            tb = ttk.Button(baris, text="Foto…", width=7)
            tb.configure(command=lambda no=no, tb=tb: buka_foto(no, tb))
            tb.pack(side="right")
            lbl_foto[no] = ttk.Label(baris, text="", style="Kecil.TLabel")
            lbl_foto[no].pack(side="right", padx=6)
        hitung_foto()
        bb = ttk.Frame(f)
        bb.pack(fill="x", pady=(6, 0))
        ttk.Button(bb, text="Semua", command=lambda: [x.set(True) for x in v.values()]).pack(side="left")
        ttk.Button(bb, text="Kosongkan", command=lambda: [x.set(False) for x in v.values()]).pack(side="left", padx=6)
        ttk.Button(bb, text="Terakhir saja",
                   command=lambda: [x.set(no == daftar[-1][0]) for no, x in v.items()]).pack(side="left")

        def ok():
            pilih = [str(no) for no, x in v.items() if x.get()]
            if not pilih:
                messagebox.showerror("Periode", f"Centang minimal satu {nama}.", parent=d)
                return
            self.cfg[f"pilih_{jenis}"] = ",".join(pilih)
            d.destroy()
            lanjut(",".join(pilih))
        ttk.Button(bb, text="Batal", command=d.destroy).pack(side="right")
        ttk.Button(bb, text="Buat  →", style="Aksi.TButton", command=ok).pack(side="right", padx=6)

    def laporan(self, jenis):
        if not self._siap():
            return
        if not IS_WIN:
            messagebox.showwarning("Butuh Windows", "Laporan Excel/Word/PDF butuh Windows + Microsoft Excel & Word.")
            return
        if jenis in ("mingguan", "bulanan"):
            self._pilih_periode(jenis, lambda spec: self._laporan(jenis, spec))
        else:
            self._laporan(jenis, None)

    def _laporan(self, jenis, spec):
        args = [os.path.join(HERE, "buat_laporan.py")] + self._arg() + ["--output", self.folder_output(),
                                                                       "--jenis", jenis]
        if spec:
            args += ["--minggu" if jenis == "mingguan" else "--bulan", spec]
        fmt = self.v_format.get()
        if fmt == "excel":
            args.append("--tanpa-pdf")
        elif fmt == "pdf":
            args.append("--hanya-pdf")
        if not messagebox.askokcancel(f"Laporan {jenis}", "Tutup dulu file Excel/Word hasil sebelumnya yang masih "
                                                         "terbuka.\n\nLanjut?"):
            return
        hasil = os.path.join(self.folder_output(), bl.nama_hasil("Laporan Pengawasan", self.folder_output(), ".pdf")) \
            if jenis == "lengkap" and fmt != "excel" else None
        self._riwayat = f"Laporan {jenis}" + (f" {spec}" if spec else "")
        self.jalankan(args, f"Laporan {jenis}", hasil)

    def _ppt(self, jenis):
        if not self._siap():
            return

        def lanjut(spec):
            m = self.v_model.get().strip()
            ai = ["--ai", "tanpa"] if (not m or m == TANPA_AI) else ["--ai", "ollama", "--model", m]
            args = ([os.path.join(HERE, "buat_ppt.py")] + self._arg() + [f"--{jenis}", spec] + ai
                    + ["--output", os.path.join(self.folder_output(), "PRESENTASI")])
            self._riwayat = f"PPT {jenis} {spec}"
            self.jalankan(args, f"PPT {jenis}")
        self._pilih_periode(jenis, lanjut)

    def ppt_mingguan(self):
        self._ppt("mingguan")

    def ppt_bulanan(self):
        self._ppt("bulanan")

    # ------------------------------------------------------------ proses
    def jalankan(self, args, judul, hasil=None, exe=None):
        if self.proses:
            messagebox.showinfo("Sedang berjalan", "Tunggu proses sebelumnya selesai.")
            return
        self._tulis(f"\n▶ {judul}\n", "info")
        self.judul_proses, self.log_proses = judul, []
        if FROZEN and not exe:  # .exe: jalankan script di dalam proses ini
            modul = os.path.splitext(os.path.basename(args[0]))[0]
            self.proses = ProsesDalam(self.q, modul, args[1:], hasil)
            self._sibuk(True)
            self.b_stop.configure(state="disabled")
            return
        cmd = ([exe] if exe else [python_exe(), "-u"]) + args
        env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUNBUFFERED="1")
        try:
            self.proses = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, env=env,
                                           cwd=SKILL_DIR, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        except FileNotFoundError as e:
            self._tulis(f"Gagal menjalankan: {e}\n", "err")
            self.proses = None
            return
        self._sibuk(True)
        threading.Thread(target=self._pembaca, args=(self.proses, hasil), daemon=True).start()

    def _pembaca(self, p, hasil):
        buf = b""
        while True:
            ch = p.stdout.read(1)
            if not ch:
                break
            if ch in (b"\n", b"\r"):
                if buf:
                    self.q.put(("baris", buf.decode("utf-8", "replace"), ch == b"\r"))
                buf = b""
            else:
                buf += ch
        if buf:
            self.q.put(("baris", buf.decode("utf-8", "replace"), False))
        self.q.put(("selesai", p.wait(), hasil))

    def _baca_antrian(self):
        try:
            while True:
                item = self.q.get_nowait()
                if item[0] == "baris":
                    self._baris(RE_ANSI.sub("", item[1]).rstrip(), item[2])
                elif item[0] == "selesai":
                    self._selesai(item[1], item[2])
                elif item[0] == "ai":
                    self._status_ai(item[1], item[2])
        except queue.Empty:
            pass
        self.after(80, self._baca_antrian)

    def _baris(self, teks, progres):
        if not teks.strip():
            return
        progres = progres or bool(re.search(r"\d+%\s*▕|pulling .*\d+%", teks))
        if self.baris_progres and progres:
            self.log.delete("end-2l", "end-1l")
        getattr(self, "log_proses", []).append(teks)
        tag = ("err" if re.search(r"Traceback|Error|GAGAL|TIDAK DITEMUKAN|tidak bisa", teks) else
               "warn" if teks.lstrip().startswith("*") else "ok" if teks.startswith("Selesai") else None)
        self._tulis(teks + "\n", tag)
        self.baris_progres = progres
        m = re.match(r"Selesai: (.+?\.(?:pptx|pdf))", teks)
        if m:
            self.file_terakhir = m.group(1).strip()

    def _selesai(self, kode, hasil):
        self.proses = None
        self.baris_progres = False
        self._sibuk(False)
        riwayat, self._riwayat = getattr(self, "_riwayat", None), None
        if kode == 0 and riwayat:
            try:
                self._catat_riwayat(riwayat)
            except Exception:  # noqa: BLE001
                pass
        if kode == 0:
            if hasil and os.path.exists(hasil):
                self.file_terakhir = hasil
            self._tulis("✔ Selesai.\n", "ok")
        else:
            self._tulis(f"✖ Berhenti dengan kode {kode}. Lihat pesan di atas.\n", "err")
        for b_ in (self.b_buka_hasil, getattr(self, "b_buka_hasil2", None)):
            if b_ is not None:
                b_.configure(state="normal" if self.file_terakhir else "disabled")
        self.cek_ollama()
        log = getattr(self, "log_proses", [])
        try:
            os.makedirs(DATA_APP, exist_ok=True)
            with open(os.path.join(DATA_APP, "log_proses_terakhir.txt"), "w", encoding="utf-8") as f:
                f.write("\n".join([getattr(self, "judul_proses", "")] + log))
        except Exception:  # noqa: BLE001
            pass
        if self.halaman != "fisik":
            return
        judul = getattr(self, "judul_proses", "Proses")
        if kode == 0 and hasil and os.path.exists(hasil):
            if messagebox.askyesno(judul, f"Selesai.\n\nHasil:\n{hasil}\n\nBuka file sekarang?", parent=self):
                buka(hasil)
        elif kode == 0:
            messagebox.showinfo(judul, "Selesai.\n\n" + "\n".join(log[-8:]), parent=self)
        else:
            messagebox.showerror(judul, "Gagal. Pesan terakhir:\n\n" + "\n".join(log[-12:]) +
                                 f"\n\nLog lengkap: {os.path.join(DATA_APP, 'log_proses_terakhir.txt')}", parent=self)

    def _tulis(self, teks, tag=None):
        self.log.insert("end", teks, tag)
        self.log.see("end")

    def _sibuk(self, ya):
        for b in self.tombol + self.tombol_fisik:
            b.configure(state="disabled" if ya else "normal")
        self.b_stop.configure(state="normal" if ya else "disabled")
        if ya:
            self.pb.start(12)
        else:
            self.pb.stop()

    def hentikan(self):
        if self.proses:
            self.proses.terminate()
            self._tulis("Dihentikan oleh pengguna.\n", "err")

    # ------------------------------------------------------------ simpan
    def _simpan(self):
        self.cfg.update({
            "kontrak": {k: v.get().strip() for k, v in self.v_k.items()},
            "logo": {k: v.get().strip() for k, v in self.v_logo.items()},
            "catatan": self.v_catatan.get().strip(),
            "kendala": [x.strip() for x in self.t_kendala.get("1.0", "end").splitlines() if x.strip()],
            "fisik": self.v_fisik.get().strip(), "output": self.v_output.get().strip(),
            "fisik2": self.v_fisik2.get().strip(), "output2": self.v_out2.get().strip(),
            "model": self.v_model.get().strip(),
            "periode_minggu": self.v_minggu.get().strip(), "periode_bulan": self.v_bulan.get().strip(),
            "format": self.v_format.get(),
        })
        try:
            self._simpan_proyek()
        except Exception as e:  # noqa: BLE001
            print("simpan proyek:", e)
        simpan_cfg({k: v for k, v in self.cfg.items() if k not in KUNCI_PROYEK})

    def _tutup(self):
        if self.proses and not messagebox.askyesno("Keluar", "Proses masih berjalan. Hentikan dan keluar?"):
            return
        if self.proses:
            self.proses.terminate()
        if getattr(self, "estimasi", None) is not None:
            try:
                self.estimasi.simpan_sekarang()
            except Exception:  # noqa: BLE001
                pass
        self._simpan()
        self.destroy()


if __name__ == "__main__":
    App().mainloop()
