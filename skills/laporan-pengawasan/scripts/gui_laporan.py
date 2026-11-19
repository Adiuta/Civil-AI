#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
GUI Laporan Pengawasan (Tkinter, bawaan Python).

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
import glob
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
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL_DIR = os.path.dirname(HERE)
sys.path.insert(0, HERE)
import buat_laporan as bl  # noqa: E402  (aturan folder & form yang sama dengan script)

try:
    from PIL import Image, ImageTk
except Exception:  # pratinjau logo saja; GUI tetap jalan tanpa Pillow
    Image = ImageTk = None

OLLAMA_URL = "http://localhost:11434"
TANPA_AI = "Tanpa AI (kalimat baku)"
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
    ("Konsultan Pengawas", "konsultan", "mis. CV. Anjaya Wiyarta"),
    ("No. SPK", "no_spk", ""),
    ("Tanggal SPK", "tgl_spk", "format: 05 Juni 2026"),
    ("Nilai SPK", "nilai_spk", "mis. Rp 16.744.000"),
    ("No. SPMK", "no_spmk", "kosong = tampil \"-\""),
]
LOGO = [
    ("Logo perusahaan", "logo_perusahaan", "logo konsultan: laporan mingguan & cover PPT"),
    ("Logo / kop OPD", "logo_opd", "kop dinas: laporan mingguan, cover & pembatas"),
    ("Tanda tangan", "tanda tangan direktur", "tanda tangan + stempel direktur: Kata Pengantar"),
]
GAMBAR_PAKET = [("1_denah", "Denah"), ("2_tampak", "Tampak"), ("3_potongan", "Potongan"), ("peta_lokasi", "Peta")]


# ------------------------------------------------------------------ util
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


def python_exe():
    exe = sys.executable
    if IS_WIN and exe.lower().endswith("pythonw.exe"):
        kand = exe[:-len("pythonw.exe")] + "python.exe"
        if os.path.exists(kand):
            return kand
    return exe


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
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Laporan Pengawasan")
        self.geometry("1000x940")
        self.minsize(900, 760)
        self.cfg = muat_cfg()
        self.q = queue.Queue()
        self.proses = None
        self.file_terakhir = ""
        self.baris_progres = False
        self._thumb = {}
        self._gaya()
        self._bangun()
        self.after(100, self._baca_antrian)
        self.after(300, self.cek_ollama)
        self.protocol("WM_DELETE_WINDOW", self._tutup)

    def _gaya(self):
        st = ttk.Style(self)
        for t in ("vista", "clam"):
            if t in st.theme_names():
                st.theme_use(t)
                break
        st.configure("Judul.TLabel", font=("Segoe UI", 15, "bold"), foreground="#1F3864")
        st.configure("Sub.TLabel", foreground="#595959")
        st.configure("Kecil.TLabel", foreground="#7F7F7F", font=("Segoe UI", 8))
        st.configure("Aksi.TButton", font=("Segoe UI", 10, "bold"), padding=(10, 8))
        st.configure("TLabelframe.Label", font=("Segoe UI", 10, "bold"), foreground="#1F3864")
        st.configure("TNotebook.Tab", padding=(14, 6), font=("Segoe UI", 10, "bold"))

    # ------------------------------------------------------------ susunan
    def _bangun(self):
        top = ttk.Frame(self, padding=(12, 10, 12, 4))
        top.pack(fill="x")
        ttk.Label(top, text="Laporan Pengawasan", style="Judul.TLabel").pack(anchor="w")
        ttk.Label(top, text="Excel • Word • PDF • PowerPoint — template bawaan app; angka dihitung script, "
                            "AI lokal hanya menulis narasi", style="Sub.TLabel").pack(anchor="w")
        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="x", padx=10, pady=(4, 0))
        t1, t2, t3 = (ttk.Frame(self.nb, padding=10) for _ in range(3))
        self.nb.add(t1, text="1. Data kontrak & logo")
        self.nb.add(t2, text="2. Laporan fisik")
        self.nb.add(t3, text="3. AI & periode")
        self._tab_kontrak(t1)
        self._tab_fisik(t2)
        self._tab_ai(t3)
        self._aksi()
        self._log()
        self._muat_awal()
        self.nb.select(1 if self.v_fisik.get() and self._kontrak_terisi() else 0)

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
        ttk.Button(bb, text="Impor dari file DATA KONTRAK….txt", command=self.impor_kontrak).pack(side="left")
        ttk.Button(bb, text="Simpan", command=self.simpan_data).pack(side="left", padx=6)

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
        fc = ttk.LabelFrame(kanan, text="Catatan pengawas", padding=8)
        fc.pack(fill="both", expand=True, pady=(8, 0))
        ttk.Label(fc, text="Catatan default tiap minggu").pack(anchor="w")
        self.v_catatan = tk.StringVar()
        ttk.Entry(fc, textvariable=self.v_catatan).pack(fill="x")
        ttk.Label(fc, text="Kendala (satu per baris)").pack(anchor="w", pady=(6, 0))
        self.t_kendala = tk.Text(fc, height=3, font=("Segoe UI", 9))
        self.t_kendala.pack(fill="both", expand=True)

    def _tab_fisik(self, f):
        ff = ttk.Frame(f)
        ff.pack(fill="x")
        self.v_fisik = tk.StringVar()
        self.v_output = tk.StringVar()
        for i, (lbl, var, ket) in enumerate((
                ("Folder laporan fisik", self.v_fisik,
                 "DATA FISIK\\<nama paket>\\ berisi: laporan fisik .xlsx, 1_denah / 2_tampak / 3_potongan / "
                 "peta_lokasi (.png/.jpg), dokumentasi\\minggu_1 … minggu_N (maks. 4 foto)"),
                ("Folder output", self.v_output, "kosong = folder LAPORAN PENGAWASAN di sebelah folder laporan fisik"))):
            ttk.Label(ff, text=lbl, width=18).grid(row=i * 2, column=0, sticky="w")
            ttk.Entry(ff, textvariable=var).grid(row=i * 2, column=1, sticky="ew", padx=6)
            ttk.Button(ff, text="Pilih…", command=lambda v=var, l=lbl: self.pilih_folder(v, l)).grid(row=i * 2, column=2)
            ttk.Label(ff, text=ket, style="Kecil.TLabel").grid(row=i * 2 + 1, column=1, sticky="w", padx=6)
        ff.columnconfigure(1, weight=1)
        bar = ttk.Frame(f)
        bar.pack(fill="x", pady=(8, 2))
        ttk.Label(bar, text="Kelengkapan per paket", font=("Segoe UI", 10, "bold"), foreground="#1F3864").pack(side="left")
        ttk.Button(bar, text="Periksa ulang", command=self._proyek_berubah).pack(side="right")
        ttk.Button(bar, text="Buka folder", command=lambda: buka(self.v_fisik.get().strip())).pack(side="right", padx=6)
        kol = ("paket", "xlsx", "denah", "tampak", "potongan", "peta", "foto")
        self.tv = ttk.Treeview(f, columns=kol, show="headings", height=5)
        for k, judul, w in (("paket", "Paket", 150), ("xlsx", "Laporan fisik (.xlsx)", 230), ("denah", "Denah", 60),
                            ("tampak", "Tampak", 60), ("potongan", "Potongan", 70), ("peta", "Peta", 50),
                            ("foto", "Foto dokumentasi", 200)):
            self.tv.heading(k, text=judul)
            self.tv.column(k, width=w, anchor="w" if k in ("paket", "xlsx", "foto") else "center")
        self.tv.tag_configure("kurang", foreground="#B45F06")
        self.tv.pack(fill="x")
        self.lbl_fisik = ttk.Label(f, text="", style="Sub.TLabel")
        self.lbl_fisik.pack(anchor="w", pady=(4, 0))
        self.v_fisik.trace_add("write", lambda *_: self.after_idle(self._proyek_berubah))

    def _tab_ai(self, f):
        fa = ttk.LabelFrame(f, text="AI lokal (narasi PPT)", padding=8)
        fa.pack(side="left", fill="both", expand=True, padx=(0, 5))
        ttk.Label(fa, text="Model").grid(row=0, column=0, sticky="w")
        self.v_model = tk.StringVar()
        self.cb_model = ttk.Combobox(fa, textvariable=self.v_model, values=[TANPA_AI] + MODEL_SARAN, width=28)
        self.cb_model.grid(row=0, column=1, sticky="ew", padx=6)
        ttk.Button(fa, text="Cek", width=6, command=self.cek_ollama).grid(row=0, column=2)
        self.lbl_ai = tk.Label(fa, text="● memeriksa Ollama…", fg="#888", anchor="w")
        self.lbl_ai.grid(row=1, column=0, columnspan=3, sticky="w", pady=(6, 2))
        ttk.Button(fa, text="Unduh model terpilih", command=self.unduh_model).grid(row=2, column=0, columnspan=2,
                                                                                  sticky="w", pady=2)
        ttk.Label(fa, text="VRAM 6 GB: qwen3:4b-instruct (±2 detik/narasi, 100% GPU).\n"
                           "qwen3:8b lebih berat (sebagian di CPU, ±20 detik/narasi).",
                  style="Kecil.TLabel", justify="left").grid(row=3, column=0, columnspan=3, sticky="w", pady=(4, 0))
        self.v_model.trace_add("write", lambda *_: self._status_ai(*getattr(self, "_ai_terakhir", (None, []))))
        fa.columnconfigure(1, weight=1)

        fp = ttk.LabelFrame(f, text="Paket & periode", padding=8)
        fp.pack(side="left", fill="both", expand=True, padx=(5, 0))
        ttk.Label(fp, text="Paket").grid(row=0, column=0, sticky="w")
        self.v_paket = tk.StringVar(value="Semua paket")
        self.cb_paket = ttk.Combobox(fp, textvariable=self.v_paket, state="readonly", width=24)
        self.cb_paket.grid(row=0, column=1, columnspan=2, sticky="ew", padx=6)
        self.v_minggu, self.v_bulan = tk.StringVar(value="1"), tk.StringVar(value="1")
        self.v_minggu_akhir, self.v_bulan_akhir = tk.BooleanVar(value=True), tk.BooleanVar(value=True)
        ttk.Label(fp, text="Minggu ke-").grid(row=1, column=0, sticky="w", pady=(6, 0))
        self.sp_minggu = ttk.Spinbox(fp, from_=1, to=30, textvariable=self.v_minggu, width=6)
        self.sp_minggu.grid(row=1, column=1, sticky="w", padx=6, pady=(6, 0))
        ttk.Checkbutton(fp, text="terakhir", variable=self.v_minggu_akhir, command=self._atur_spin).grid(
            row=1, column=2, sticky="w", pady=(6, 0))
        ttk.Label(fp, text="Bulan ke-").grid(row=2, column=0, sticky="w", pady=(4, 0))
        self.sp_bulan = ttk.Spinbox(fp, from_=1, to=12, textvariable=self.v_bulan, width=6)
        self.sp_bulan.grid(row=2, column=1, sticky="w", padx=6, pady=(4, 0))
        ttk.Checkbutton(fp, text="terakhir", variable=self.v_bulan_akhir, command=self._atur_spin).grid(
            row=2, column=2, sticky="w", pady=(4, 0))
        ttk.Button(fp, text="Lihat minggu/bulan tersedia", command=self.lihat_daftar).grid(
            row=3, column=0, columnspan=3, sticky="w", pady=(8, 0))
        fp.columnconfigure(2, weight=1)

    def _aksi(self):
        fx = ttk.LabelFrame(self, text="Buat", padding=8)
        fx.pack(fill="x", padx=10, pady=(8, 4))
        self.tombol = []
        for i, (teks, cmd) in enumerate((("Laporan Lengkap\n(Excel + Word + PDF)", self.laporan_lengkap),
                                         ("PPT Mingguan", self.ppt_mingguan), ("PPT Bulanan", self.ppt_bulanan))):
            b = ttk.Button(fx, text=teks, style="Aksi.TButton", command=cmd)
            b.grid(row=0, column=i, sticky="nsew", padx=4)
            self.tombol.append(b)
        sisi = ttk.Frame(fx)
        sisi.grid(row=0, column=3, sticky="nsew", padx=4)
        self.v_tanpa_pdf = tk.BooleanVar(value=False)
        ttk.Checkbutton(sisi, text="Laporan lengkap tanpa PDF", variable=self.v_tanpa_pdf).pack(anchor="w")
        ttk.Button(sisi, text="Buka folder output", command=lambda: buka(self.folder_output())).pack(fill="x", pady=(4, 2))
        self.b_buka_hasil = ttk.Button(sisi, text="Buka hasil terakhir", state="disabled",
                                       command=lambda: buka(self.file_terakhir))
        self.b_buka_hasil.pack(fill="x")
        for i in range(4):
            fx.columnconfigure(i, weight=1)

    def _log(self):
        fl = ttk.LabelFrame(self, text="Proses", padding=6)
        fl.pack(fill="both", expand=True, padx=10, pady=(4, 10))
        bar = ttk.Frame(fl)
        bar.pack(fill="x")
        self.pb = ttk.Progressbar(bar, mode="indeterminate")
        self.pb.pack(side="left", fill="x", expand=True)
        self.b_stop = ttk.Button(bar, text="Hentikan", state="disabled", command=self.hentikan)
        self.b_stop.pack(side="left", padx=(6, 0))
        ttk.Button(bar, text="Bersihkan", command=lambda: self.log.delete("1.0", "end")).pack(side="left", padx=4)
        self.log = ScrolledText(fl, height=8, font=("Consolas", 9), wrap="word")
        self.log.pack(fill="both", expand=True, pady=(6, 0))
        for tag, warna in (("err", "#C62828"), ("ok", "#2E7D32"), ("info", "#1F3864"), ("warn", "#B45F06")):
            self.log.tag_config(tag, foreground=warna)

    # ------------------------------------------------------------ data awal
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
        self.t_kendala.insert("1.0", "\n".join(c.get("kendala", konf.get("kendala") or [])))
        self.v_fisik.set(c.get("fisik") or (FISIK_DEFAULT if os.path.isdir(FISIK_DEFAULT) else ""))
        self.v_output.set(c.get("output", ""))
        self.v_model.set(c.get("model", MODEL_SARAN[0]))
        self.v_minggu.set(str(c.get("minggu", 1)))
        self.v_minggu_akhir.set(c.get("minggu_akhir", True))
        self.v_bulan.set(str(c.get("bulan", 1)))
        self.v_bulan_akhir.set(c.get("bulan_akhir", True))
        self.v_tanpa_pdf.set(c.get("tanpa_pdf", False))
        self._atur_spin()
        self._proyek_berubah()

    def _baca_form(self, path):
        if not path or not os.path.exists(path):
            return {}
        isian = bl.baca_form_kontrak(path)
        label_ke_key = {lbl.upper(): key for lbl, key, _ in FIELD_KONTRAK}
        return {label_ke_key[lab]: v for lab, v in isian.items() if lab in label_ke_key}

    def _kontrak_terisi(self):
        return bool(self.v_k["pekerjaan"].get().strip() and self.v_k["konsultan"].get().strip())

    # ------------------------------------------------------------ tab 1
    def impor_kontrak(self):
        p = filedialog.askopenfilename(title="Pilih file DATA KONTRAK PENGAWASAN.txt",
                                       filetypes=[("Teks", "*.txt"), ("Semua", "*.*")])
        if not p:
            return
        k = self._baca_form(p)
        if not k:
            messagebox.showwarning("Impor", "Tidak ada isian kontrak yang dikenali di file itu.")
            return
        for key, v in self.v_k.items():
            if key in k:
                v.set(k[key])
        self._tulis(f"Data kontrak diimpor dari {p}\n", "info")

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

    def simpan_data(self, diam=False):
        """Tulis isian tab 1 ke folder data app: form kontrak, konfigurasi, src/ (logo)."""
        tgl = self.v_k["tgl_spk"].get().strip()
        if tgl and bl.parse_tgl(tgl) is None:
            messagebox.showerror("Tanggal SPK", f"Tanggal SPK tidak dikenali: '{tgl}'.\nTulis seperti: 05 Juni 2026")
            self.nb.select(0)
            return False
        os.makedirs(os.path.join(DATA_APP, "src"), exist_ok=True)
        baris = [f"{lbl:<19}: {' '.join(self.v_k[key].get().split())}" for lbl, key, _ in FIELD_KONTRAK]
        with open(os.path.join(DATA_APP, bl.FORM_KONTRAK), "w", encoding="utf-8") as f:
            f.write("# Dibuat otomatis oleh GUI Laporan Pengawasan. Ubah lewat GUI (tab Data kontrak & logo).\n\n"
                    + "\n".join(baris) + "\n")
        konf = {}
        for p in (os.path.join(DATA_APP, "konfigurasi_laporan.json"), os.path.join(SKILL_DIR, "konfigurasi_laporan.json")):
            try:
                with open(p, encoding="utf-8") as f:
                    konf = json.load(f)
                break
            except Exception:
                continue
        konf.setdefault("catatan_mingguan", {})
        konf["catatan_mingguan"]["default"] = self.v_catatan.get().strip()
        konf["kendala"] = [x.strip() for x in self.t_kendala.get("1.0", "end").splitlines() if x.strip()]
        with open(os.path.join(DATA_APP, "konfigurasi_laporan.json"), "w", encoding="utf-8") as f:
            json.dump(konf, f, ensure_ascii=False, indent=2)
        kurang = []
        for lbl, key, _ in LOGO:
            for lama in glob.glob(os.path.join(DATA_APP, "src", key + ".*")):
                os.remove(lama)
            p = self.v_logo[key].get().strip()
            if p and os.path.exists(p):
                shutil.copyfile(p, os.path.join(DATA_APP, "src", key + os.path.splitext(p)[1].lower()))
            else:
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

    def _proyek_berubah(self):
        folder = self.v_fisik.get().strip()
        paket = paket_di(folder)
        self.paket = paket
        self.tv.delete(*self.tv.get_children())
        kurang = 0
        for p in paket:
            g = p["gambar"]
            foto = f"minggu {rentang(p['minggu'])} ({p['n_foto']} foto)" if p["minggu"] else "belum ada"
            lengkap = g["1_denah"] and g["peta_lokasi"] and p["minggu"]
            kurang += not lengkap
            self.tv.insert("", "end", values=(p["label"], p["xlsx"], *("✔" if g[k] else "—" for k, _ in GAMBAR_PAKET),
                                              foto), tags=() if lengkap else ("kurang",))
        self.cb_paket["values"] = ["Semua paket"] + [p["nama_filter"] for p in paket if p["nama_filter"]]
        if self.v_paket.get() not in self.cb_paket["values"]:
            self.v_paket.set("Semua paket")
        if not folder:
            t = "Pilih folder laporan fisik (DATA FISIK)."
        elif not paket:
            t = "⚠ Tidak ada laporan fisik .xlsx di folder ini."
        else:
            t = (f"{len(paket)} paket ditemukan. Hasil: {self.folder_output()}"
                 + (f"   •   {kurang} paket belum lengkap (gambar/foto boleh menyusul)" if kurang else ""))
        self.lbl_fisik.configure(text=t)

    def folder_output(self):
        out = self.v_output.get().strip()
        if out:
            return out
        f = self.v_fisik.get().strip()
        return os.path.join(bl.lokasi_data(f)[0], "LAPORAN PENGAWASAN") if f else ""

    # ------------------------------------------------------------ tab 3
    def _atur_spin(self):
        self.sp_minggu.configure(state="disabled" if self.v_minggu_akhir.get() else "normal")
        self.sp_bulan.configure(state="disabled" if self.v_bulan_akhir.get() else "normal")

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
        if not paket_di(self.v_fisik.get().strip()):
            messagebox.showerror("Laporan fisik", "Pilih folder laporan fisik yang berisi Excel laporan fisik.\n\n"
                                 "Susunan: DATA FISIK\\<nama paket>\\<laporan fisik>.xlsx")
            self.nb.select(1)
            return False
        return self.simpan_data(diam=True)

    def _arg(self):
        return [self.v_fisik.get().strip(), "--data-app", DATA_APP]

    def laporan_lengkap(self):
        if not self._siap():
            return
        if not IS_WIN:
            messagebox.showwarning("Butuh Windows", "Laporan lengkap butuh Windows + Microsoft Excel & Word.")
            return
        if not messagebox.askokcancel("Laporan lengkap", "Tutup dulu file Excel/Word hasil sebelumnya yang masih "
                                                         "terbuka.\n\nLanjut?"):
            return
        args = [os.path.join(HERE, "buat_laporan.py")] + self._arg() + ["--output", self.folder_output()]
        if self.v_tanpa_pdf.get():
            args.append("--tanpa-pdf")
        hasil = None if self.v_tanpa_pdf.get() else os.path.join(self.folder_output(), "LAPORAN PENGAWASAN.pdf")
        self.jalankan(args, "Laporan lengkap", hasil)

    def _ppt(self, jenis):
        if not self._siap():
            return
        akhir = (self.v_minggu_akhir if jenis == "mingguan" else self.v_bulan_akhir).get()
        n = "terakhir" if akhir else (self.v_minggu if jenis == "mingguan" else self.v_bulan).get().strip()
        if n != "terakhir" and not n.isdigit():
            messagebox.showerror("Periode", "Nomor minggu/bulan harus angka.")
            return
        m = self.v_model.get().strip()
        ai = ["--ai", "tanpa"] if (not m or m == TANPA_AI) else ["--ai", "ollama", "--model", m]
        paket = ["--paket", self.v_paket.get()] if self.v_paket.get() not in ("", "Semua paket") else []
        args = ([os.path.join(HERE, "buat_ppt.py")] + self._arg() + [f"--{jenis}", n] + paket + ai
                + ["--output", os.path.join(self.folder_output(), "PRESENTASI")])
        self.jalankan(args, f"PPT {jenis}")

    def ppt_mingguan(self):
        self._ppt("mingguan")

    def ppt_bulanan(self):
        self._ppt("bulanan")

    def lihat_daftar(self):
        if self._siap():
            self.jalankan([os.path.join(HERE, "buat_ppt.py")] + self._arg() + ["--daftar"], "Daftar periode")

    # ------------------------------------------------------------ proses
    def jalankan(self, args, judul, hasil=None, exe=None):
        if self.proses:
            messagebox.showinfo("Sedang berjalan", "Tunggu proses sebelumnya selesai.")
            return
        cmd = ([exe] if exe else [python_exe(), "-u"]) + args
        self._tulis(f"\n▶ {judul}\n", "info")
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
        tag = ("err" if re.search(r"Traceback|Error|GAGAL|TIDAK DITEMUKAN|tidak bisa", teks) else
               "warn" if teks.lstrip().startswith("*") else "ok" if teks.startswith("Selesai") else None)
        self._tulis(teks + "\n", tag)
        self.baris_progres = progres
        m = re.match(r"Selesai: (.+?\.pptx)", teks)
        if m:
            self.file_terakhir = m.group(1).strip()

    def _selesai(self, kode, hasil):
        self.proses = None
        self.baris_progres = False
        self._sibuk(False)
        if kode == 0:
            if hasil and os.path.exists(hasil):
                self.file_terakhir = hasil
            self._tulis("✔ Selesai.\n", "ok")
        else:
            self._tulis(f"✖ Berhenti dengan kode {kode}. Lihat pesan di atas.\n", "err")
        self.b_buka_hasil.configure(state="normal" if self.file_terakhir else "disabled")
        self.cek_ollama()

    def _tulis(self, teks, tag=None):
        self.log.insert("end", teks, tag)
        self.log.see("end")

    def _sibuk(self, ya):
        for b in self.tombol:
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
            "model": self.v_model.get().strip(),
            "minggu": self.v_minggu.get(), "minggu_akhir": self.v_minggu_akhir.get(),
            "bulan": self.v_bulan.get(), "bulan_akhir": self.v_bulan_akhir.get(),
            "tanpa_pdf": self.v_tanpa_pdf.get(),
        })
        simpan_cfg(self.cfg)

    def _tutup(self):
        if self.proses and not messagebox.askyesno("Keluar", "Proses masih berjalan. Hentikan dan keluar?"):
            return
        if self.proses:
            self.proses.terminate()
        self._simpan()
        self.destroy()


if __name__ == "__main__":
    App().mainloop()
