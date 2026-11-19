#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
GUI Laporan Pengawasan (Tkinter, bawaan Python — tidak perlu install apa-apa).

- Pilih folder proyek, folder template, folder output
- Pilih model AI lokal (Ollama) atau tanpa AI; cek status & unduh model
- Pilih paket dan periode (minggu / bulan, atau "terakhir")
- Tombol: Laporan Lengkap (Excel+Word+PDF), PPT Mingguan, PPT Bulanan
- Log proses tampil di jendela; pengaturan diingat untuk pemakaian berikutnya

Jalankan: klik dua kali "Buka GUI.bat" di folder skill, atau
    pythonw scripts/gui_laporan.py
"""
import json
import os
import queue
import re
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
import buat_laporan as bl  # noqa: E402  (lokasi_data, cari_paket, cari_file_data)
OLLAMA_URL = "http://localhost:11434"
TANPA_AI = "Tanpa AI (kalimat baku)"
MODEL_SARAN = ["qwen3:4b-instruct", "qwen3:8b", "qwen3:4b"]
PROYEK_DEFAULT = r"G:\My Drive\LAPORAN PENGAWASAN\DATA FISIK"
IS_WIN = sys.platform.startswith("win")
RE_ANSI = re.compile(r"\x1b\[[0-9;?]*[A-Za-z]")

if IS_WIN:
    CFG_PATH = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "laporan-pengawasan", "gui.json")
else:
    CFG_PATH = os.path.join(os.path.expanduser("~"), ".config", "laporan-pengawasan", "gui.json")


def muat_cfg():
    try:
        with open(CFG_PATH, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def simpan_cfg(cfg):
    try:
        os.makedirs(os.path.dirname(CFG_PATH), exist_ok=True)
        with open(CFG_PATH, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def python_exe():
    """Python untuk menjalankan script (python.exe, bukan pythonw.exe, agar output terbaca)."""
    exe = sys.executable
    if IS_WIN and exe.lower().endswith("pythonw.exe"):
        kand = exe[:-len("pythonw.exe")] + "python.exe"
        if os.path.exists(kand):
            return kand
    return exe


def paket_di(folder):
    """[(label, path xlsx)] dari folder laporan fisik yang dipilih (aturan sama dengan script)."""
    if not folder or not os.path.isdir(folder):
        return []
    proyek, base = bl.lokasi_data(folder)
    try:
        pk = bl.cari_paket(proyek, "LAPORAN FISIK.xlsx", None, base)
    except Exception:
        return []
    return [(p["label"] or os.path.splitext(os.path.basename(p["data"]))[0], p["data"])
            for p in pk if os.path.exists(p["data"])]


def output_default(folder):
    if not folder:
        return ""
    proyek, _ = bl.lokasi_data(folder)
    return os.path.join(proyek, "LAPORAN PENGAWASAN")


def buka(path):
    if not path or not os.path.exists(path):
        messagebox.showwarning("Tidak ada", f"Belum ada:\n{path}")
        return
    if IS_WIN:
        os.startfile(path)  # noqa: S606
    else:
        subprocess.Popen(["xdg-open", path])


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Laporan Pengawasan")
        self.geometry("940x880")
        self.minsize(860, 720)
        self.cfg = muat_cfg()
        self.q = queue.Queue()
        self.proses = None
        self.file_terakhir = ""
        self.baris_progres = False
        self._gaya()
        self._bangun()
        self.after(100, self._baca_antrian)
        self.after(300, self.cek_ollama)
        self.protocol("WM_DELETE_WINDOW", self._tutup)

    # ------------------------------------------------------------ tampilan
    def _gaya(self):
        st = ttk.Style(self)
        if "vista" in st.theme_names():
            st.theme_use("vista")
        elif "clam" in st.theme_names():
            st.theme_use("clam")
        st.configure("Judul.TLabel", font=("Segoe UI", 15, "bold"), foreground="#1F3864")
        st.configure("Sub.TLabel", foreground="#595959")
        st.configure("Aksi.TButton", font=("Segoe UI", 10, "bold"), padding=(10, 8))
        st.configure("TLabelframe.Label", font=("Segoe UI", 10, "bold"), foreground="#1F3864")

    def _bangun(self):
        pad = {"padx": 10, "pady": 4}
        top = ttk.Frame(self, padding=(12, 10, 12, 0))
        top.pack(fill="x")
        ttk.Label(top, text="Laporan Pengawasan", style="Judul.TLabel").pack(anchor="w")
        ttk.Label(top, text="Excel • Word • PDF • PowerPoint mingguan/bulanan — angka dihitung script, "
                            "AI lokal hanya menulis narasi", style="Sub.TLabel").pack(anchor="w")

        # --- folder
        ff = ttk.LabelFrame(self, text="1. Folder", padding=8)
        ff.pack(fill="x", **pad)
        proyek0 = self.cfg.get("fisik") or (PROYEK_DEFAULT if os.path.isdir(PROYEK_DEFAULT) else "")
        self.v_proyek = tk.StringVar(value=proyek0)
        self.v_output = tk.StringVar(value=self.cfg.get("output", ""))
        baris = [("Laporan fisik", self.v_proyek,
                  "folder DATA FISIK: satu subfolder per paket berisi laporan fisik .xlsx "
                  "(+ foto di dokumentasi\\minggu_N)"),
                 ("Folder output", self.v_output, "kosong = folder LAPORAN PENGAWASAN di sebelah folder laporan fisik")]
        for i, (lbl, var, ket) in enumerate(baris):
            ttk.Label(ff, text=lbl, width=15).grid(row=i * 2, column=0, sticky="w")
            ttk.Entry(ff, textvariable=var).grid(row=i * 2, column=1, sticky="ew", padx=6)
            ttk.Button(ff, text="Pilih…", command=lambda v=var, l=lbl: self.pilih_folder(v, l)).grid(
                row=i * 2, column=2)
            ttk.Label(ff, text=ket, style="Sub.TLabel", font=("Segoe UI", 8)).grid(
                row=i * 2 + 1, column=1, sticky="w", padx=6)
        self.lbl_data = tk.Label(ff, text="", anchor="w", justify="left", fg="#595959")
        self.lbl_data.grid(row=len(baris) * 2, column=0, columnspan=2, sticky="w", pady=(4, 0))
        ttk.Button(ff, text="Data kontrak & catatan…", command=self.edit_data).grid(
            row=len(baris) * 2, column=2, pady=(4, 0))
        ff.columnconfigure(1, weight=1)
        self.v_proyek.trace_add("write", lambda *_: self.after_idle(self._proyek_berubah))

        # --- AI & periode berdampingan
        tengah = ttk.Frame(self)
        tengah.pack(fill="x", **pad)
        fa = ttk.LabelFrame(tengah, text="2. AI lokal (narasi PPT)", padding=8)
        fa.pack(side="left", fill="both", expand=True, padx=(0, 5))
        ttk.Label(fa, text="Model").grid(row=0, column=0, sticky="w")
        self.v_model = tk.StringVar(value=self.cfg.get("model", MODEL_SARAN[0]))
        self.cb_model = ttk.Combobox(fa, textvariable=self.v_model, values=[TANPA_AI] + MODEL_SARAN, width=28)
        self.cb_model.grid(row=0, column=1, sticky="ew", padx=6)
        ttk.Button(fa, text="Cek", width=6, command=self.cek_ollama).grid(row=0, column=2)
        self.lbl_ai = tk.Label(fa, text="● memeriksa Ollama…", fg="#888", anchor="w")
        self.lbl_ai.grid(row=1, column=0, columnspan=3, sticky="w", pady=(6, 2))
        ttk.Button(fa, text="Unduh model terpilih", command=self.unduh_model).grid(
            row=2, column=0, columnspan=2, sticky="w", pady=2)
        ttk.Label(fa, text="Disarankan untuk VRAM 6 GB: qwen3:4b-instruct (cepat, 100% GPU).\n"
                           "qwen3:8b lebih berat (sebagian di CPU, ±20 detik per narasi).",
                  style="Sub.TLabel", font=("Segoe UI", 8), justify="left").grid(
            row=3, column=0, columnspan=3, sticky="w", pady=(4, 0))
        fa.columnconfigure(1, weight=1)

        fp = ttk.LabelFrame(tengah, text="3. Paket & periode", padding=8)
        fp.pack(side="left", fill="both", expand=True, padx=(5, 0))
        ttk.Label(fp, text="Paket").grid(row=0, column=0, sticky="w")
        self.v_paket = tk.StringVar(value="Semua paket")
        self.cb_paket = ttk.Combobox(fp, textvariable=self.v_paket, state="readonly", width=24)
        self.cb_paket.grid(row=0, column=1, columnspan=2, sticky="ew", padx=6)
        self.v_minggu = tk.StringVar(value=str(self.cfg.get("minggu", 1)))
        self.v_minggu_akhir = tk.BooleanVar(value=self.cfg.get("minggu_akhir", True))
        self.v_bulan = tk.StringVar(value=str(self.cfg.get("bulan", 1)))
        self.v_bulan_akhir = tk.BooleanVar(value=self.cfg.get("bulan_akhir", True))
        ttk.Label(fp, text="Minggu ke-").grid(row=1, column=0, sticky="w", pady=(6, 0))
        self.sp_minggu = ttk.Spinbox(fp, from_=1, to=30, textvariable=self.v_minggu, width=6)
        self.sp_minggu.grid(row=1, column=1, sticky="w", padx=6, pady=(6, 0))
        ttk.Checkbutton(fp, text="terakhir", variable=self.v_minggu_akhir,
                        command=self._atur_spin).grid(row=1, column=2, sticky="w", pady=(6, 0))
        ttk.Label(fp, text="Bulan ke-").grid(row=2, column=0, sticky="w", pady=(4, 0))
        self.sp_bulan = ttk.Spinbox(fp, from_=1, to=12, textvariable=self.v_bulan, width=6)
        self.sp_bulan.grid(row=2, column=1, sticky="w", padx=6, pady=(4, 0))
        ttk.Checkbutton(fp, text="terakhir", variable=self.v_bulan_akhir,
                        command=self._atur_spin).grid(row=2, column=2, sticky="w", pady=(4, 0))
        ttk.Button(fp, text="Lihat minggu/bulan tersedia", command=self.lihat_daftar).grid(
            row=3, column=0, columnspan=3, sticky="w", pady=(8, 0))
        fp.columnconfigure(2, weight=1)
        self._atur_spin()

        # --- aksi
        fx = ttk.LabelFrame(self, text="4. Buat", padding=8)
        fx.pack(fill="x", **pad)
        self.tombol = []
        for i, (teks, cmd) in enumerate((("Laporan Lengkap\n(Excel + Word + PDF)", self.laporan_lengkap),
                                         ("PPT Mingguan", self.ppt_mingguan),
                                         ("PPT Bulanan", self.ppt_bulanan))):
            b = ttk.Button(fx, text=teks, style="Aksi.TButton", command=cmd)
            b.grid(row=0, column=i, sticky="nsew", padx=4)
            self.tombol.append(b)
        sisi = ttk.Frame(fx)
        sisi.grid(row=0, column=3, sticky="nsew", padx=4)
        self.v_tanpa_pdf = tk.BooleanVar(value=self.cfg.get("tanpa_pdf", False))
        ttk.Checkbutton(sisi, text="Laporan lengkap tanpa PDF", variable=self.v_tanpa_pdf).pack(anchor="w")
        ttk.Button(sisi, text="Buka folder output", command=lambda: buka(self.folder_output())).pack(
            fill="x", pady=(4, 2))
        self.b_buka_hasil = ttk.Button(sisi, text="Buka hasil terakhir", state="disabled",
                                       command=lambda: buka(self.file_terakhir))
        self.b_buka_hasil.pack(fill="x")
        for i in range(4):
            fx.columnconfigure(i, weight=1)

        # --- log
        fl = ttk.LabelFrame(self, text="Proses", padding=6)
        fl.pack(fill="both", expand=True, padx=10, pady=(4, 10))
        bar = ttk.Frame(fl)
        bar.pack(fill="x")
        self.pb = ttk.Progressbar(bar, mode="indeterminate")
        self.pb.pack(side="left", fill="x", expand=True)
        self.b_stop = ttk.Button(bar, text="Hentikan", state="disabled", command=self.hentikan)
        self.b_stop.pack(side="left", padx=(6, 0))
        ttk.Button(bar, text="Bersihkan", command=lambda: self.log.delete("1.0", "end")).pack(side="left", padx=4)
        self.log = ScrolledText(fl, height=12, font=("Consolas", 9), wrap="word")
        self.log.pack(fill="both", expand=True, pady=(6, 0))
        self.log.tag_config("err", foreground="#C62828")
        self.log.tag_config("ok", foreground="#2E7D32")
        self.log.tag_config("info", foreground="#1F3864")
        self._proyek_berubah()

    def _atur_spin(self):
        self.sp_minggu.configure(state="disabled" if self.v_minggu_akhir.get() else "normal")
        self.sp_bulan.configure(state="disabled" if self.v_bulan_akhir.get() else "normal")

    # ------------------------------------------------------------ folder
    def pilih_folder(self, var, judul):
        awal = var.get() or self.v_proyek.get() or os.path.expanduser("~")
        if not os.path.isdir(awal):
            awal = os.path.dirname(awal)
        p = filedialog.askdirectory(title=f"Pilih {judul.lower()}", initialdir=awal if os.path.isdir(awal) else None)
        if p:
            var.set(os.path.normpath(p))

    def _proyek_berubah(self):
        folder = self.v_proyek.get().strip()
        paket = paket_di(folder)
        self.cb_paket["values"] = ["Semua paket"] + [lbl for lbl, _ in paket if lbl]
        if self.v_paket.get() not in self.cb_paket["values"]:
            self.v_paket.set("Semua paket")
        self._info_data()

    def _file_data(self):
        proyek = bl.lokasi_data(self.v_proyek.get().strip())[0] if self.v_proyek.get().strip() else ""
        return (bl.cari_file_data(bl.FORM_KONTRAK, proyek) or os.path.join(SKILL_DIR, bl.FORM_KONTRAK),
                bl.cari_file_data("konfigurasi_laporan.json", proyek) or os.path.join(SKILL_DIR, "konfigurasi_laporan.json"),
                proyek)

    def _info_data(self):
        folder = self.v_proyek.get().strip()
        paket = paket_di(folder)
        kontrak, _, proyek = self._file_data()
        asal = "folder proyek" if os.path.dirname(kontrak) == proyek else "folder app"
        _, src = bl.folder_template_src(proyek) if proyek else (None, None)
        ttd = any(os.path.exists(os.path.join(f, "tanda tangan direktur" + e))
                  for f in (src, os.path.join(proyek, "src") if proyek else None, os.path.join(SKILL_DIR, "src"))
                  if f for e in bl.IMG_EXT)
        if not folder:
            teks = "Pilih folder laporan fisik."
        elif not paket:
            teks = "⚠ Tidak ada laporan fisik .xlsx di folder ini."
        else:
            teks = (f"✔ {len(paket)} paket: " + ", ".join(lbl or "1 paket" for lbl, _ in paket) +
                    f"   •   data kontrak: {asal}   •   tanda tangan: {'ada' if ttd else 'BELUM ADA'}")
        self.lbl_data.configure(text=teks, fg="#C62828" if (folder and not paket) else "#595959")

    def edit_data(self):
        kontrak, konfig, _ = self._file_data()
        for p in (kontrak, konfig):
            if not os.path.exists(p):
                continue
            if IS_WIN:
                subprocess.Popen(["notepad.exe", p])
            else:
                buka(p)
        self._tulis(f"Membuka {kontrak}\n         {konfig}\nSimpan di Notepad, lalu buat ulang laporan.\n", "info")

    def folder_output(self):
        out = self.v_output.get().strip()
        return out or output_default(self.v_proyek.get().strip())

    def _cek_folder(self):
        folder = self.v_proyek.get().strip()
        if not folder or not os.path.isdir(folder):
            messagebox.showerror("Laporan fisik", "Pilih folder laporan fisik (DATA FISIK) dulu.")
            return False
        if not paket_di(folder):
            messagebox.showerror("Laporan fisik", "Tidak ada laporan fisik .xlsx di folder itu.\n\n"
                                 "Susunan: DATA FISIK\\<nama paket>\\<laporan fisik>.xlsx")
            return False
        self._simpan()
        return True

    def _arg_umum(self):
        return [self.v_proyek.get().strip()]

    def _arg_paket(self):
        p = self.v_paket.get()
        return ["--paket", p] if p and p != "Semua paket" else []

    def _arg_ai(self):
        m = self.v_model.get().strip()
        if not m or m == TANPA_AI:
            return ["--ai", "tanpa"]
        return ["--ai", "ollama", "--model", m]

    # ------------------------------------------------------------ aksi
    def laporan_lengkap(self):
        if not self._cek_folder():
            return
        if not IS_WIN:
            messagebox.showwarning("Butuh Windows", "Laporan lengkap butuh Windows + Microsoft Excel & Word.")
            return
        if not messagebox.askokcancel("Laporan lengkap",
                                      "Tutup dulu file Excel/Word hasil sebelumnya yang masih terbuka.\n\nLanjut?"):
            return
        args = [os.path.join(HERE, "buat_laporan.py")] + self._arg_umum() + ["--output", self.folder_output()]
        if self.v_tanpa_pdf.get():
            args.append("--tanpa-pdf")
        hasil = None if self.v_tanpa_pdf.get() else os.path.join(self.folder_output(), "LAPORAN PENGAWASAN.pdf")
        self.jalankan(args, "Laporan lengkap", hasil)

    def _ppt(self, jenis):
        if not self._cek_folder():
            return
        akhir = (self.v_minggu_akhir if jenis == "mingguan" else self.v_bulan_akhir).get()
        n = "terakhir" if akhir else (self.v_minggu if jenis == "mingguan" else self.v_bulan).get().strip()
        if n != "terakhir" and not n.isdigit():
            messagebox.showerror("Periode", "Nomor minggu/bulan harus angka.")
            return
        args = ([os.path.join(HERE, "buat_ppt.py")] + self._arg_umum() + [f"--{jenis}", n] + self._arg_paket()
                + self._arg_ai() + ["--output", os.path.join(self.folder_output(), "PRESENTASI")])
        self.jalankan(args, f"PPT {jenis}")

    def ppt_mingguan(self):
        self._ppt("mingguan")

    def ppt_bulanan(self):
        self._ppt("bulanan")

    def lihat_daftar(self):
        if not self._cek_folder():
            return
        self.jalankan([os.path.join(HERE, "buat_ppt.py")] + self._arg_umum() + ["--daftar"] + self._arg_paket(),
                      "Daftar periode")

    # ------------------------------------------------------------ proses
    def jalankan(self, args, judul, hasil=None, exe=None):
        if self.proses:
            messagebox.showinfo("Sedang berjalan", "Tunggu proses sebelumnya selesai.")
            return
        cmd = ([exe] if exe else [python_exe(), "-u"]) + args
        self._tulis(f"\n▶ {judul}\n", "info")
        env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUNBUFFERED="1")
        try:
            self.proses = subprocess.Popen(
                cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, env=env, cwd=SKILL_DIR,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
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
        kode = p.wait()
        self.q.put(("selesai", kode, hasil))

    def _baca_antrian(self):
        try:
            while True:
                item = self.q.get_nowait()
                if item[0] == "baris":
                    self._baris(RE_ANSI.sub("", item[1]).rstrip(), item[2])
                elif item[0] == "selesai":
                    self._selesai(item[1], item[2])
                elif item[0] == "ai":
                    self._status_ai(*item[1:])
        except queue.Empty:
            pass
        self.after(80, self._baca_antrian)

    def _baris(self, teks, progres):
        if not teks.strip():
            return
        progres = progres or bool(re.search(r"\d+%\s*▕|pulling .*\d+%", teks))
        if self.baris_progres and progres:
            self.log.delete("end-2l", "end-1l")  # ganti baris progres sebelumnya
        tag = "err" if re.search(r"Traceback|Error|GAGAL|TIDAK DITEMUKAN|tidak bisa", teks) else (
            "ok" if teks.startswith("Selesai") else None)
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
        (self.pb.start if ya else self.pb.stop)(*([12] if ya else []))

    def hentikan(self):
        if self.proses:
            self.proses.terminate()
            self._tulis("Dihentikan oleh pengguna.\n", "err")

    # ------------------------------------------------------------ Ollama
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
        self.model_ada = model
        nilai = [TANPA_AI] + model + [m for m in MODEL_SARAN if m not in model and f"{m}:latest" not in model]
        self.cb_model["values"] = nilai
        pilih = self.v_model.get()
        if aktif:
            ada = pilih == TANPA_AI or pilih in model or f"{pilih}:latest" in model
            teks = f"● Ollama aktif — {len(model)} model terpasang"
            if not ada:
                teks += f"  (model '{pilih}' belum diunduh)"
            self.lbl_ai.configure(text=teks, fg="#2E7D32" if ada else "#E08A00")
        else:
            self.lbl_ai.configure(text="● Ollama tidak aktif — buka aplikasi Ollama, atau pakai Tanpa AI",
                                  fg="#C62828")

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

    # ------------------------------------------------------------ simpan
    def _simpan(self):
        self.cfg.update({
            "fisik": self.v_proyek.get().strip(),
            "output": self.v_output.get().strip(), "model": self.v_model.get().strip(),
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
