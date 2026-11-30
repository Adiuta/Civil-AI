#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Halaman "Estimasi RAB" di Civil AI Workspace: RAB berbasis AHSP, rekap, RAP, kebutuhan bahan, jadwal & kurva S,
progres lapangan — semua dihitung langsung di aplikasi (estimasi_hitung) dan bisa diekspor ke Excel / PDF.

Penyimpanan (folder data aplikasi, AppData):
  <data>/estimasi/database_ahsp.json            database AHSP (harga + analisa + daftar harga per daerah) — diisi
                                                sekali lewat tab Database
  <data>/estimasi/proyek/<id>/proyek.json       satu proyek: nama, setting, baris RAB, jadwal, progres,
                                                folder hasil, riwayat ekspor. Logo hanya dirujuk path-nya.
File hasil (Excel / PDF) disimpan di folder pilihan pengguna.
"""
import datetime as dt
import json
import os
import re
import shutil
import threading
import tkinter as tk
from tkinter import filedialog, messagebox

import customtkinter as ctk

import estimasi_db as edb
import estimasi_hitung as eh
import ui
import ui as ttk

KOLOM_RAB = (("no", "NO", 44, "center"), ("uraian", "URAIAN PEKERJAAN", 330, "w"), ("kode", "KODE AHSP", 96, "w"),
             ("sat", "SAT", 54, "center"), ("vol", "VOLUME", 84, "e"), ("harga", "HARGA SATUAN", 110, "e"),
             ("jumlah", "JUMLAH (Rp)", 130, "e"), ("manual", "HARGA MANUAL", 104, "e"))
BISA_EDIT_RAB = ("uraian", "kode", "sat", "vol", "manual")
LAPIS_DASAR = "Harga dasar (semua proyek)"
LAPIS_PROYEK = "Khusus proyek ini"
AWAL_DAERAH = "Daerah: "
TANPA_DAERAH = "(Harga dasar)"


def rp(x, des=0):
    if x is None or x == "":
        return ""
    try:
        s = f"{float(x):,.{des}f}"
    except (TypeError, ValueError):
        return str(x)
    return s.replace(",", "#").replace(".", ",").replace("#", ".")


def pct(x, des=2):
    if x is None or x == "":
        return ""
    return f"{float(x) * 100:.{des}f}%".replace(".", ",")


def angka_id(teks):
    """'1.234,5' / '1234.5' / '12,5' -> float; '' -> None."""
    t = str(teks or "").strip().replace(" ", "").replace("Rp", "").replace("%", "")
    if not t:
        return None
    if "," in t and "." in t:
        t = t.replace(".", "").replace(",", ".") if t.rindex(",") > t.rindex(".") else t.replace(",", "")
    elif "," in t:
        t = t.replace(",", ".")
    elif t.count(".") > 1:
        t = t.replace(".", "")
    try:
        return float(t)
    except ValueError:
        return None


def harga_id(teks):
    """Seperti angka_id, tetapi '1.500' / '300.000' dibaca sebagai ribuan (isian harga rupiah)."""
    t = str(teks or "").strip().replace(" ", "").replace("Rp", "")
    if re.fullmatch(r"-?\d{1,3}(\.\d{3})+(,\d*)?", t):
        t = t.replace(".", "")
    return angka_id(t)


def warna(w):
    return ui.warna(w)


# ------------------------------------------------------------------ penyimpanan proyek
class Gudang:
    def __init__(self, folder):
        self.folder = folder
        self.dir_proyek = os.path.join(folder, "proyek")

    def daftar(self):
        hasil = []
        if os.path.isdir(self.dir_proyek):
            for pid in os.listdir(self.dir_proyek):
                d = self.baca(pid)
                if d is None:
                    continue
                hasil.append({"id": pid, "nama": d.get("nama") or pid, "diubah": d.get("diubah", ""),
                              "n_baris": sum(1 for b in d.get("rab", []) if b.get("kode") or b.get("manual")),
                              "total": d.get("ringkas", {}).get("total"), "lokasi": d.get("setting", {}).get("lokasi", "")})
        return sorted(hasil, key=lambda x: x["diubah"], reverse=True)

    def baca(self, pid):
        try:
            with open(os.path.join(self.dir_proyek, pid, "proyek.json"), encoding="utf-8") as f:
                return json.load(f)
        except (OSError, ValueError):
            return None

    def tulis(self, pid, data):
        d = os.path.join(self.dir_proyek, pid)
        os.makedirs(d, exist_ok=True)
        data["diubah"] = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
        tmp = os.path.join(d, "proyek.json.tmp")
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=1)
        os.replace(tmp, os.path.join(d, "proyek.json"))

    def baru(self, nama, isi=None):
        dasar = re.sub(r"[^\w-]+", "_", nama).strip("_")[:30] or "estimasi"
        pid, i = dasar, 2
        while os.path.exists(os.path.join(self.dir_proyek, pid)):
            pid, i = f"{dasar}_{i}", i + 1
        data = {"nama": nama, "dibuat": dt.datetime.now().strftime("%Y-%m-%d %H:%M"), "setting": {"nama": nama},
                "rab": [], "jadwal": {}, "progres": {}}
        data.update(isi or {})
        data["nama"] = nama
        self.tulis(pid, data)
        return pid

    def ganti_kode(self, lama, baru, kecuali=None):
        """Kode analisa diganti: perbarui baris RAB di semua proyek tersimpan (kecuali proyek yang sedang dibuka,
        yang diperbarui di memori). -> daftar nama proyek yang diubah."""
        diubah = []
        if not os.path.isdir(self.dir_proyek):
            return diubah
        for pid in os.listdir(self.dir_proyek):
            if pid == kecuali:
                continue
            d = self.baca(pid)
            if d is not None and edb.ganti_kode_rab(d, lama, baru):
                self.tulis(pid, d)
                diubah.append(d.get("nama") or pid)
        return diubah

    def hapus(self, pid):
        shutil.rmtree(os.path.join(self.dir_proyek, pid), ignore_errors=True)


# ------------------------------------------------------------------ editor sel Treeview
class EditorSel:
    """Edit sel Treeview di tempat (klik dua kali / Enter / F2). simpan(iid, kolom, teks) -> True bila diterima."""

    def __init__(self, tv, kolom_boleh, simpan, boleh_baris=None):
        self.tv, self.kolom_boleh, self.simpan, self.boleh_baris = tv, kolom_boleh, simpan, boleh_baris
        self.ent = None
        tv.bind("<Double-1>", self._klik, add="+")
        tv.bind("<Return>", lambda e: self._mulai_pilih(), add="+")
        tv.bind("<F2>", lambda e: self._mulai_pilih(), add="+")

    def _kolom_id(self, x):
        c = self.tv.identify_column(x)
        try:
            return self.tv["columns"][int(c[1:]) - 1]
        except (ValueError, IndexError):
            return None

    def _klik(self, ev):
        iid = self.tv.identify_row(ev.y)
        kol = self._kolom_id(ev.x)
        if iid and kol:
            self.mulai(iid, kol)

    def _mulai_pilih(self):
        sel = self.tv.selection()
        if sel:
            kol = self.kolom_boleh(sel[0])[0] if callable(self.kolom_boleh) else self.kolom_boleh[0]
            self.mulai(sel[0], kol)

    def _boleh(self, iid):
        return self.kolom_boleh(iid) if callable(self.kolom_boleh) else self.kolom_boleh

    def mulai(self, iid, kol):
        if kol not in self._boleh(iid):
            return
        self.tutup()
        self.tv.see(iid)
        self.tv.update_idletasks()
        bb = self.tv.bbox(iid, kol)
        if not bb:
            return
        x, y, w, h = bb
        nilai = self.tv.set(iid, kol)
        self.ent = tk.Entry(self.tv, relief="solid", bd=1, font=("Segoe UI", 10),
                            justify="right" if self.tv.column(kol, "anchor") == "e" else "left")
        self.ent.insert(0, nilai)
        self.ent.select_range(0, "end")
        self.ent.place(x=x, y=y, width=max(w, 60), height=h)
        self.ent.focus_set()
        self.ent.bind("<Return>", lambda e: self._selesai(iid, kol, 1))
        self.ent.bind("<KP_Enter>", lambda e: self._selesai(iid, kol, 1))
        self.ent.bind("<Tab>", lambda e: self._selesai(iid, kol, 0, True) or "break")
        self.ent.bind("<Escape>", lambda e: self.tutup())
        self.ent.bind("<FocusOut>", lambda e: self._selesai(iid, kol, 0))

    def tutup(self):
        if self.ent is not None:
            e, self.ent = self.ent, None
            e.destroy()

    def _selesai(self, iid, kol, turun, kanan=False):
        if self.ent is None:
            return
        teks = self.ent.get()
        self.tutup()
        self.simpan(iid, kol, teks)
        if kanan:
            boleh = list(self._boleh(iid))
            if kol in boleh and boleh.index(kol) + 1 < len(boleh):
                self.tv.after(10, lambda: self.mulai(iid, boleh[boleh.index(kol) + 1]))
        elif turun:
            nxt = self.tv.next(iid)
            if nxt:
                self.tv.selection_set(nxt)
                self.tv.focus(nxt)
                self.tv.see(nxt)
        self.tv.focus_set()


def tabel(induk, kolom, tinggi=14, pilih="browse", tree=False, geser=False):
    """Treeview + scrollbar dalam satu bingkai. kolom: [(id, judul, lebar, anchor)]."""
    bingkai = ctk.CTkFrame(induk, fg_color="transparent")
    tv = ttk.Treeview(bingkai, columns=[k[0] for k in kolom], show="tree headings" if tree else "headings",
                      height=tinggi, selectmode=pilih)
    for k, judul, w, a in kolom:
        tv.heading(k, text=judul)
        tv.column(k, width=w, anchor=a, stretch=a == "w")
    if tree:
        tv.column("#0", width=24, stretch=False)
    sb = ctk.CTkScrollbar(bingkai, command=tv.yview, button_color=ui.GARIS, button_hover_color=ui.REDUP)
    tv.configure(yscrollcommand=sb.set)
    sb.pack(side="right", fill="y")
    if geser:  # tabel lebar: gulir mendatar
        hs = ctk.CTkScrollbar(bingkai, orientation="horizontal", command=tv.xview, button_color=ui.GARIS,
                              button_hover_color=ui.REDUP)
        tv.configure(xscrollcommand=hs.set)
        hs.pack(side="bottom", fill="x")
        for k, _, w, a in kolom:
            tv.column(k, stretch=False)
    tv.pack(side="left", fill="both", expand=True)
    tv.tag_configure("judul", background="#DDEBF7", font=("Segoe UI", 10, "bold"))
    tv.tag_configure("total", background="#FFF2CC", font=("Segoe UI", 10, "bold"))
    tv.tag_configure("merah", foreground="#C62828")
    tv.tag_configure("redup", foreground="#8A8A8A")
    tv.tag_configure("gantt", background="#E3EEFA")
    return bingkai, tv


def kurva(canvas, label, seri, judul=""):
    """Gambar kurva S sederhana di Canvas. seri: [(nama, [nilai 0..1 atau None], warna, putus)]."""
    c = canvas
    c.delete("all")
    W, H = max(c.winfo_width(), 300), max(c.winfo_height(), 180)
    kiri, kanan, atas, bawah = 46, 150, 24, 30
    teks, garis = warna(ui.TEKS), warna(ui.GARIS)
    c.configure(bg=warna(ui.KARTU))
    if judul:
        c.create_text(kiri, 10, text=judul, anchor="w", fill=teks, font=("Segoe UI", 10, "bold"))
    n = max((len(s[1]) for s in seri), default=0)
    lw, lh = W - kiri - kanan, H - atas - bawah
    for i in range(0, 11, 2):
        y = atas + lh - lh * i / 10
        c.create_line(kiri, y, kiri + lw, y, fill=garis)
        c.create_text(kiri - 6, y, text=f"{i * 10}%", anchor="e", fill=teks, font=("Segoe UI", 8))
    if n == 0:
        return
    dx = lw / max(n - 1, 1)
    langkah = max(1, n // 12)
    for i in range(0, n, langkah):
        c.create_text(kiri + dx * i, atas + lh + 12, text=label[i] if i < len(label) and label[i] else str(i + 1),
                      fill=teks, font=("Segoe UI", 8))
    for j, (nama, nilai, wr, putus) in enumerate(seri):
        titik = [(kiri + dx * i, atas + lh - lh * min(max(v, 0), 1.05)) for i, v in enumerate(nilai) if v is not None]
        if len(titik) >= 2:
            c.create_line(*[k for t in titik for k in t], fill=wr, width=2, dash=(6, 4) if putus else None)
        for x, y in titik:
            c.create_oval(x - 2, y - 2, x + 2, y + 2, fill=wr, outline=wr)
        ly = atas + 10 + j * 18
        c.create_line(W - kanan + 14, ly, W - kanan + 38, ly, fill=wr, width=2, dash=(6, 4) if putus else None)
        c.create_text(W - kanan + 44, ly, text=nama, anchor="w", fill=teks, font=("Segoe UI", 9))


# ------------------------------------------------------------------ halaman
class HalamanEstimasi:
    TAB = ("Dashboard", "Setting", "RAB", "Rekap", "RAP", "Kebutuhan", "Analisa", "Jadwal", "Progres", "Database")

    def __init__(self, app, induk, folder_data):
        self.app = app
        self.folder = os.path.join(folder_data, "estimasi")
        self.gudang = Gudang(self.folder)
        self.db = edb.muat(self.folder)
        self.pid = None
        self.p = None
        self.e = None
        self._tunda = None
        self._tab_aktif = None
        self.lapis = LAPIS_DASAR  # daftar harga yang sedang diedit di tab Database / editor analisa
        self.induk = induk
        self._bar(induk)
        self.nb = ttk.Notebook(induk)
        self.nb.pack(fill="both", expand=True, padx=24, pady=(2, 12))
        self.f = {}
        for t in self.TAB:
            fr = ttk.Frame(self.nb)
            self.nb.add(fr, text=f" {t} ")
            self.f[t] = fr
        self.nb._seg.configure(command=self._ganti_tab)
        self._tab_dashboard(self.f["Dashboard"])
        self._tab_setting(self.f["Setting"])
        self._tab_rab(self.f["RAB"])
        self._tab_rekap(self.f["Rekap"])
        self._tab_rap(self.f["RAP"])
        self._tab_kebutuhan(self.f["Kebutuhan"])
        self._tab_analisa(self.f["Analisa"])
        self._tab_jadwal(self.f["Jadwal"])
        self._tab_progres(self.f["Progres"])
        self._tab_database(self.f["Database"])
        cfg = app.cfg.setdefault("estimasi", {})
        ada = [x["id"] for x in self.gudang.daftar()]
        pid = cfg.get("aktif") if cfg.get("aktif") in ada else (ada[0] if ada else None)
        if pid is None:
            pid = self.gudang.baru("Proyek Estimasi 1")
        self.buka(pid)
        self.nb.select(self.TAB.index("Database") if not self.db.get("analisa") else self.TAB.index("RAB"))
        self._segarkan_tab()

    # ------------------------------------------------------------ bar proyek
    def _bar(self, induk):
        k = ui.Kartu(induk)
        k.pack(fill="x", padx=24, pady=(4, 6))
        b = ctk.CTkFrame(k, fg_color="transparent")
        b.pack(fill="x", padx=16, pady=10)
        ctk.CTkLabel(b, text="Proyek", font=ui.huruf(12), text_color=ui.REDUP).pack(side="left")
        self.lbl_nama = ctk.CTkLabel(b, text="", font=ui.huruf(13, True), text_color=ui.TEKS, anchor="w")
        self.lbl_nama.pack(side="left", padx=(8, 12))
        self.lbl_info = ctk.CTkLabel(b, text="", font=ui.huruf(12), text_color=ui.REDUP, anchor="w")
        self.lbl_info.pack(side="left", fill="x", expand=True)
        for teks, cmd, gaya in (("PDF", lambda: self.ekspor(pdf=True), "TButton"),
                                ("Ekspor Excel…", lambda: self.ekspor(pdf=False), "Aksi.TButton"),
                                ("Ganti nama…", self.ganti_nama, "TButton"),
                                ("Buka proyek…", self.dialog_proyek, "TButton"),
                                ("+ Proyek baru…", self.proyek_baru, "TButton")):
            ttk.Button(b, text=teks, command=cmd, style=gaya).pack(side="right", padx=(6, 0))

    def _label(self):
        if not self.p:
            return
        self.lbl_nama.configure(text=self.p.get("nama", ""))
        e = self.e
        r = self.p.get("riwayat") or {}
        teks = (f"{len(e.items)} item  •  RAB {rp(e.total)}  •  + PPN {rp(e.total_ppn)}" if e else "")
        _ = r
        self.lbl_info.configure(text=teks)

    # ------------------------------------------------------------ proyek
    def buka(self, pid):
        if self.pid and self.p is not None:
            self.simpan_sekarang()
        d = self.gudang.baca(pid)
        if d is None:
            return
        self.pid, self.p = pid, d
        self.app.cfg.setdefault("estimasi", {})["aktif"] = pid
        self.hitung()
        self._lapis_awal()
        self._isi_setting()
        self._segarkan_tab(paksa=True)

    def simpan_sekarang(self):
        if self._tunda:
            try:
                self.induk.after_cancel(self._tunda)
            except Exception:  # noqa: BLE001
                pass
            self._tunda = None
        if self.pid and self.p is not None:
            if self.e:
                self.p["ringkas"] = {"total": self.e.total, "total_ppn": self.e.total_ppn}
            self.gudang.tulis(self.pid, self.p)

    def ubah(self, segarkan=True):
        """Data proyek berubah: hitung ulang, simpan (ditunda sebentar), segarkan tab aktif."""
        self.hitung()
        if segarkan:
            self._segarkan_tab(paksa=True)
        if self._tunda:
            self.induk.after_cancel(self._tunda)
        self._tunda = self.induk.after(700, self.simpan_sekarang)

    def hitung(self):
        try:
            self.e = eh.Estimasi(self.db, self.p or {})
        except Exception as ex:  # noqa: BLE001
            self.e = None
            print("estimasi:", ex)
        self._label()

    def _tanya(self, judul, teks, awal=""):
        d = ctk.CTkInputDialog(title=judul, text=teks)
        if awal:
            d.after(200, lambda: (d._entry.insert(0, awal), d._entry.select_range(0, "end")))
        return " ".join((d.get_input() or "").split())

    def proyek_baru(self, parent=None):
        nama = self._tanya("Proyek baru", "Nama proyek estimasi:")
        if not nama:
            return
        isi = {}
        if self.p and messagebox.askyesno("Proyek baru", "Salin setting (pelaksana, PPN, O&P, parameter RAP, "
                                          "pengesahan) dari proyek yang sedang dibuka?", parent=parent or self.app):
            st = json.loads(json.dumps(self.p.get("setting") or {}))
            for k in ("nama", "lokasi", "nodok", "tahun", "dana", "kota_tgl"):
                st.pop(k, None)
            isi["setting"] = st
        isi.setdefault("setting", {})["nama"] = nama
        self.buka(self.gudang.baru(nama, isi))
        self.nb.select(self.TAB.index("Setting"))
        self._segarkan_tab()

    def ganti_nama(self, pid=None):
        pid = pid or self.pid
        d = self.p if pid == self.pid else self.gudang.baca(pid)
        nama = self._tanya("Ganti nama proyek", "Nama proyek estimasi:", d.get("nama", ""))
        if not nama:
            return False
        d["nama"] = nama
        self.gudang.tulis(pid, d)
        self._label()
        return True

    def dialog_proyek(self):
        self.simpan_sekarang()
        d = ui.Jendela(self.app)
        d.title("Buka proyek estimasi")
        d.transient(self.app)
        d.geometry("1000x520")
        f = ttk.Frame(d, padding=12)
        f.pack(fill="both", expand=True)
        ttk.Label(f, text="Pilih proyek lalu klik Buka (atau klik dua kali). Data proyek disimpan di aplikasi; file "
                          "hasil Excel/PDF di folder pilihan Anda.", style="Kecil.TLabel").pack(anchor="w")
        bar = ttk.Frame(f)
        bar.pack(side="bottom", fill="x")
        bk, tv = tabel(f, [("nama", "Proyek", 340, "w"), ("lokasi", "Lokasi", 220, "w"), ("item", "Item", 60, "center"),
                           ("total", "Nilai RAB", 150, "e"), ("diubah", "Diubah", 140, "center")], tinggi=12)
        tv.configure(style="Besar.Treeview")
        bk.pack(fill="both", expand=True, pady=8)

        def isi():
            tv.delete(*tv.get_children())
            for x in self.gudang.daftar():
                tv.insert("", "end", iid=x["id"], values=(("● " if x["id"] == self.pid else "") + x["nama"], x["lokasi"],
                                                         x["n_baris"], rp(x["total"]), x["diubah"]))
            if self.pid and tv.exists(self.pid):
                tv.selection_set(self.pid)

        def pilih():
            s = tv.selection()
            return s[0] if s else None

        def buka_():
            pid = pilih()
            if pid:
                d.destroy()
                self.buka(pid)

        def hapus():
            pid = pilih()
            if not pid:
                return
            if pid == self.pid:
                messagebox.showwarning("Hapus", "Proyek yang sedang dibuka tidak bisa dihapus.", parent=d)
                return
            nm = (self.gudang.baca(pid) or {}).get("nama", pid)
            if messagebox.askyesno("Hapus proyek", f"Hapus proyek estimasi '{nm}'?\n\nHanya data proyek di aplikasi "
                                   "yang dihapus; file Excel/PDF hasil ekspor tidak disentuh.", icon="warning",
                                   parent=d):
                self.gudang.hapus(pid)
                isi()

        def duplikat():
            pid = pilih()
            if not pid:
                return
            src = self.gudang.baca(pid)
            nama = self._tanya("Duplikat proyek", "Nama proyek baru:", (src.get("nama", "") + " (salinan)"))
            if nama:
                isi_ = {k: v for k, v in src.items() if k in ("setting", "rab", "jadwal", "harga")}
                self.gudang.baru(nama, json.loads(json.dumps(isi_)))
                isi()

        def ganti():
            pid = pilih()
            if pid and self.ganti_nama(pid):
                isi()

        def impor():
            p = filedialog.askopenfilename(parent=d, title="Impor isian proyek dari workbook estimasi (Excel)",
                                           filetypes=[("Excel", "*.xlsx *.xlsm")])
            if not p:
                return
            try:
                isi_ = edb.baca_proyek_excel(p)
            except Exception as ex:  # noqa: BLE001
                messagebox.showerror("Impor", f"Gagal membaca file:\n{ex}", parent=d)
                return
            if not isi_["rab"]:
                messagebox.showwarning("Impor", "Tidak ditemukan sheet RAB berisi URAIAN PEKERJAAN / VOLUME.", parent=d)
                return
            nama = isi_["setting"].get("nama") or os.path.splitext(os.path.basename(p))[0]
            pid = self.gudang.baru(nama[:80], isi_)
            d.destroy()
            self.buka(pid)
            messagebox.showinfo("Impor", f"Proyek '{nama[:80]}' dibuat dari {os.path.basename(p)}: "
                                f"{len(isi_['rab'])} baris RAB, {len(isi_['progres'])} kelompok progres.\n\n"
                                "Angka dihitung ulang dengan Database AHSP aplikasi.", parent=self.app)

        tv.bind("<Double-1>", lambda e: buka_())
        ttk.Button(bar, text="Hapus…", command=hapus).pack(side="left")
        ttk.Button(bar, text="Ganti nama…", command=ganti).pack(side="left", padx=6)
        ttk.Button(bar, text="Duplikat…", command=duplikat).pack(side="left")
        ttk.Button(bar, text="Impor dari Excel…", command=impor).pack(side="left", padx=6)
        ttk.Button(bar, text="Buka", style="Aksi.TButton", command=buka_).pack(side="right")
        ttk.Button(bar, text="+ Proyek baru…", command=lambda: (d.destroy(), self.proyek_baru())).pack(
            side="right", padx=6)
        isi()

    # ------------------------------------------------------------ tab umum
    def _ganti_tab(self, nama):
        self.nb._pilih_nama(nama)
        self._segarkan_tab()

    def _segarkan_tab(self, paksa=False):
        i = self.nb.index()
        t = self.TAB[i]
        fn = getattr(self, f"_isi_{t.lower()}", None)
        if fn and self.e is not None:
            try:
                fn()
            except Exception as ex:  # noqa: BLE001
                print("segarkan", t, ex)
        self._tab_aktif = t

    # ------------------------------------------------------------ DASHBOARD
    def _tab_dashboard(self, f):
        self.dash = ctk.CTkScrollableFrame(f, fg_color="transparent", height=560)
        self.dash.pack(fill="both", expand=True)

    def _kartu_angka(self, induk, judul, isi, kolom):
        k = ui.Kartu(induk)
        k.grid(row=kolom[0], column=kolom[1], sticky="nsew", padx=6, pady=6)
        ctk.CTkLabel(k, text=judul, font=ui.huruf(13, True), text_color=ui.TEKS, anchor="w").pack(
            fill="x", padx=16, pady=(12, 4))
        for lab, v, tebal in isi:
            b = ctk.CTkFrame(k, fg_color="transparent")
            b.pack(fill="x", padx=16, pady=1)
            ctk.CTkLabel(b, text=lab, font=ui.huruf(12), text_color=ui.REDUP, anchor="w").pack(side="left")
            ctk.CTkLabel(b, text=v, font=ui.huruf(12, tebal), text_color=ui.TEKS, anchor="e").pack(side="right")
        ctk.CTkFrame(k, fg_color="transparent", height=8).pack()
        return k

    def _isi_dashboard(self):
        for w in self.dash.winfo_children():
            w.destroy()
        e = self.e
        d = e.dashboard()
        atas = ctk.CTkFrame(self.dash, fg_color="transparent")
        atas.pack(fill="x")
        for i, (lab, v) in enumerate((("NILAI RAB (excl. PPN)", rp(d["total"])), ("TOTAL + PPN", rp(d["total_ppn"])),
                                      ("JUMLAH ITEM", str(d["n_item"])), ("KELOMPOK PEKERJAAN", str(d["n_kelompok"])))):
            k = ui.Kartu(atas)
            k.grid(row=0, column=i, sticky="nsew", padx=6, pady=6)
            ctk.CTkLabel(k, text=lab, font=ui.huruf(11, True), text_color=ui.REDUP, anchor="w").pack(
                fill="x", padx=16, pady=(12, 0))
            ctk.CTkLabel(k, text=v, font=ui.huruf(20, True), text_color=ui.AKSEN, anchor="w").pack(
                fill="x", padx=16, pady=(0, 12))
            atas.grid_columnconfigure(i, weight=1, uniform="a")
        g = ctk.CTkFrame(self.dash, fg_color="transparent")
        g.pack(fill="x")
        kt = d["komp_total"] or 1
        self._kartu_angka(g, "Komposisi biaya langsung", [
            ("Upah / Tenaga", f"{rp(d['komp']['Upah'])}   ({pct(d['komp']['Upah'] / kt, 1)})", False),
            ("Material / Bahan", f"{rp(d['komp']['Bahan'])}   ({pct(d['komp']['Bahan'] / kt, 1)})", False),
            ("Alat / Peralatan", f"{rp(d['komp']['Alat'])}   ({pct(d['komp']['Alat'] / kt, 1)})", False),
            ("Overhead & Profit + item manual", rp(d["total"] - d["komp_total"]), False),
            (f"PPN {pct(e.s['ppn'], 0)}", rp(d["ppn"]), False),
            ("Rata-rata biaya per item", rp(d["rata_item"]), False)], (0, 0))
        self._kartu_angka(g, "Rencana pelaksanaan (RAP)", [
            ("Total RAP (biaya pelaksanaan)", rp(d["total_rap"]), True), ("Laba kotor (RAB − RAP)", rp(d["laba"]), True),
            ("Margin laba", pct(d["margin"] or 0), True), (e.rap["status_teks"][:60], "", False)], (0, 1))
        self._kartu_angka(g, "Kebutuhan sumber daya", [
            ("Nilai kebutuhan upah", rp(d["kebutuhan"]["Upah"]), False),
            ("Nilai kebutuhan bahan", rp(d["kebutuhan"]["Bahan"]), False),
            ("Nilai kebutuhan alat", rp(d["kebutuhan"]["Alat"]), False),
            ("Daftar harga dipakai", (e.daerah or "Harga dasar") + (
                f" + {len(self.p.get('harga'))} harga khusus proyek" if self.p.get("harga") else ""), False)], (1, 0))
        self._kartu_angka(g, "Jadwal & realisasi", [
            ("Lama pelaksanaan", d["periode"], False), ("Kumulatif rencana akhir", pct(d["rencana_akhir"]), False),
            (f"Realisasi kumulatif (periode {e.p_lapor or '-'})", pct(d["progres"]["realisasi"]), True),
            ("Deviasi vs rencana", pct(d["progres"]["deviasi"]), True),
            ("Nilai prestasi", rp(d["progres"]["prestasi"]), False)], (1, 1))
        c = d["cek"]
        k = self._kartu_angka(g, "Pemeriksaan otomatis", [
            ("Judul kelompok kembar", str(c["judul_kembar"]), False),
            ("Volume janggal (teks / negatif)", str(c["volume_janggal"]), False),
            ("Komponen dipakai tanpa harga", str(c["tanpa_harga"]), False),
            ("Kode AHSP tidak ada di database", str(c["kode_tidak_ada"]), False)], (2, 0))
        ctk.CTkLabel(k, text=d["cek_status"], font=ui.huruf(12, True), anchor="w",
                     text_color=ui.SUKSES if d["cek_status"].startswith("BERSIH") else ui.PERINGATAN).pack(
            fill="x", padx=16, pady=(0, 12))
        kel = ui.Kartu(g)
        kel.grid(row=2, column=1, sticky="nsew", padx=6, pady=6)
        ctk.CTkLabel(kel, text="Biaya per kelompok pekerjaan", font=ui.huruf(13, True), text_color=ui.TEKS,
                     anchor="w").pack(fill="x", padx=16, pady=(12, 4))
        for x in e.kelompok:
            b = ctk.CTkFrame(kel, fg_color="transparent")
            b.pack(fill="x", padx=16)
            ctk.CTkLabel(b, text=x["nama"][:48], font=ui.huruf(12), text_color=ui.REDUP, anchor="w").pack(side="left")
            ctk.CTkLabel(b, text=f"{rp(x['jumlah'])}   {pct(x['bobot'], 1)}", font=ui.huruf(12), text_color=ui.TEKS,
                         anchor="e").pack(side="right")
        if not e.kelompok:
            ctk.CTkLabel(kel, text="Belum ada kelompok (baris judul di RAB).", font=ui.huruf(12),
                         text_color=ui.REDUP).pack(padx=16, pady=(0, 12))
        for cc in range(2):
            g.grid_columnconfigure(cc, weight=1, uniform="g")
        if not self.db.get("analisa"):
            ctk.CTkLabel(self.dash, text="Database AHSP masih kosong — buka tab Database lalu impor database AHSP "
                                         "(sekali saja).", font=ui.huruf(13, True), text_color=ui.PERINGATAN).pack(
                anchor="w", padx=8, pady=8)

    # ------------------------------------------------------------ SETTING
    FIELD = (("nama", "Nama proyek"), ("lokasi", "Lokasi / Kabupaten-Kota"), ("pemilik", "Pemilik / Owner"),
             ("pelaksana", "Konsultan / Kontraktor"), ("tahun", "Tahun anggaran"), ("nodok", "Nomor dokumen / kontrak"),
             ("dana", "Sumber dana"), ("jenis", "Jenis proyek"), ("kota_tgl", "Kota & tanggal dokumen"))
    PERSEN_F = (("ppn", "PPN (%)"), ("oh", "Overhead & Profit (%)"))
    RAP_F = (("fupah", "Faktor biaya upah (%)", "Upah borongan lapangan vs upah AHSP"),
             ("fbahan", "Faktor biaya bahan (%)", "Harga beli supplier vs harga satuan RAB"),
             ("falat", "Faktor biaya alat (%)", "Sewa / operasional alat nyata vs AHSP"),
             ("flain", "Faktor biaya lain / subkon (%)", "Item berharga manual (tanpa AHSP)"),
             ("ohp", "Overhead pelaksanaan (%)", "Gaji staf lapangan, direksi keet, K3, listrik-air"),
             ("risk", "Cadangan risiko (%)", "Buffer cuaca, kenaikan harga, rework"),
             ("target", "Target margin minimum (%)", "Ambang status AMAN / WASPADA di RAP"))

    def _tab_setting(self, f):
        sf = ctk.CTkScrollableFrame(f, fg_color="transparent", height=560)
        sf.pack(fill="both", expand=True)
        kiri = ttk.LabelFrame(sf, text="Identitas proyek", padding=8)
        kiri.grid(row=0, column=0, sticky="nsew", padx=(0, 6), pady=4)
        self.v_set = {}
        for i, (k, lab) in enumerate(self.FIELD):
            ttk.Label(kiri, text=lab, width=24).grid(row=i, column=0, sticky="w", pady=2)
            v = tk.StringVar()
            ttk.Entry(kiri, textvariable=v).grid(row=i, column=1, sticky="ew", pady=2)
            self.v_set[k] = v
        r = len(self.FIELD)
        ttk.Label(kiri, text="Logo kop (opsional)", width=24).grid(row=r, column=0, sticky="w", pady=2)
        bl_ = ttk.Frame(kiri)
        bl_.grid(row=r, column=1, sticky="ew")
        self.v_set["logo"] = tk.StringVar()
        ttk.Entry(bl_, textvariable=self.v_set["logo"]).pack(side="left", fill="x", expand=True)
        ttk.Button(bl_, text="Pilih…", width=7, command=self._pilih_logo).pack(side="left", padx=(4, 0))
        kiri.columnconfigure(1, weight=1)
        kanan = ttk.LabelFrame(sf, text="Parameter biaya", padding=8)
        kanan.grid(row=0, column=1, sticky="nsew", padx=(6, 0), pady=4)
        for i, (k, lab) in enumerate(self.PERSEN_F):
            ttk.Label(kanan, text=lab, width=26).grid(row=i, column=0, sticky="w", pady=2)
            v = tk.StringVar()
            ttk.Entry(kanan, textvariable=v, width=10).grid(row=i, column=1, sticky="w", pady=2)
            self.v_set[k] = v
        ttk.Label(kanan, text="Pembulatan harga satuan (Rp)", width=26).grid(row=2, column=0, sticky="w", pady=2)
        self.v_set["bulat"] = tk.StringVar()
        ttk.Entry(kanan, textvariable=self.v_set["bulat"], width=10).grid(row=2, column=1, sticky="w", pady=2)
        ttk.Label(kanan, text="Daerah harga", width=26).grid(row=3, column=0, sticky="w", pady=2)
        self.v_set["daerah"] = tk.StringVar(value=TANPA_DAERAH)
        self.cb_daerah = ttk.Combobox(kanan, textvariable=self.v_set["daerah"], values=[TANPA_DAERAH], width=24,
                                      state="readonly")
        self.cb_daerah.grid(row=3, column=1, columnspan=2, sticky="w", pady=2)
        ttk.Label(kanan, text="Harga satuan = biaya langsung × (1 + O&P), dibulatkan ke kelipatan di atas. Harga "
                              "komponen: khusus proyek > daerah harga > harga dasar (atur di tab Database).",
                  style="Kecil.TLabel", wraplength=420).grid(row=4, column=0, columnspan=3, sticky="w", pady=(2, 8))
        ttk.Label(kanan, text="PARAMETER RAP", style="Kecil.TLabel").grid(row=5, column=0, sticky="w")
        for i, (k, lab, ket) in enumerate(self.RAP_F, 6):
            ttk.Label(kanan, text=lab, width=26).grid(row=i, column=0, sticky="w", pady=1)
            v = tk.StringVar()
            ttk.Entry(kanan, textvariable=v, width=10).grid(row=i, column=1, sticky="w", pady=1)
            ttk.Label(kanan, text=ket, style="Kecil.TLabel").grid(row=i, column=2, sticky="w", padx=6)
            self.v_set["rap." + k] = v
        r = 6 + len(self.RAP_F)
        ttk.Label(kanan, text="PARAMETER JADWAL", style="Kecil.TLabel").grid(row=r, column=0, sticky="w", pady=(8, 0))
        ttk.Label(kanan, text="Tanggal mulai (dd/mm/yyyy)", width=26).grid(row=r + 1, column=0, sticky="w", pady=1)
        self.v_set["jadwal.mulai"] = tk.StringVar()
        ttk.Entry(kanan, textvariable=self.v_set["jadwal.mulai"], width=12).grid(row=r + 1, column=1, sticky="w")
        ttk.Label(kanan, text="Satuan periode", width=26).grid(row=r + 2, column=0, sticky="w", pady=1)
        self.v_set["jadwal.unit"] = tk.StringVar(value="Minggu")
        ttk.Combobox(kanan, textvariable=self.v_set["jadwal.unit"], values=["Minggu", "Bulan"], width=13,
                     state="readonly").grid(row=r + 2, column=1, sticky="w")
        ttk.Label(kanan, text="Jumlah periode", width=26).grid(row=r + 3, column=0, sticky="w", pady=1)
        self.v_set["jadwal.periode"] = tk.StringVar()
        ttk.Entry(kanan, textvariable=self.v_set["jadwal.periode"], width=10).grid(row=r + 3, column=1, sticky="w")
        bawah = ttk.LabelFrame(sf, text="Pengesahan / tanda tangan (tampil di RAB, REKAP, RAP, KEBUTUHAN, JADWAL, "
                                        "PROGRES)", padding=8)
        bawah.grid(row=1, column=0, columnspan=2, sticky="nsew", pady=6)
        for c, t in enumerate(("Tampil", "Jabatan / peran", "Nama", "Instansi", "NIP (opsional)")):
            ttk.Label(bawah, text=t, style="Kecil.TLabel").grid(row=0, column=c, sticky="w", padx=3)
        self.v_peng = []
        for i in range(6):
            baris = {"tampil": tk.BooleanVar()}
            ttk.Checkbutton(bawah, text=f"Pihak {i + 1}", variable=baris["tampil"],
                            command=self._setting_berubah).grid(row=i + 1, column=0, sticky="w", padx=3, pady=1)
            for c, k in enumerate(("jabatan", "nama", "instansi", "nip"), 1):
                v = tk.StringVar()
                ttk.Entry(bawah, textvariable=v, width=(18, 26, 30, 22)[c - 1]).grid(row=i + 1, column=c, sticky="ew",
                                                                                    padx=3, pady=1)
                baris[k] = v
            self.v_peng.append(baris)
        for c in (1, 2, 3, 4):
            bawah.columnconfigure(c, weight=1)
        sf.grid_columnconfigure(0, weight=1)
        sf.grid_columnconfigure(1, weight=1)
        self._isi_set = False
        for v in list(self.v_set.values()) + [b[k] for b in self.v_peng for k in ("jabatan", "nama", "instansi", "nip")]:
            v.trace_add("write", lambda *_: self._setting_berubah())

    def _pilih_logo(self):
        p = filedialog.askopenfilename(title="Pilih logo kop (dipakai dari tempatnya, tidak disalin)",
                                       filetypes=[("Gambar", "*.png *.jpg *.jpeg *.bmp")])
        if p:
            self.v_set["logo"].set(os.path.normpath(p))

    def _isi_setting(self):
        self._isi_set = True
        s = eh.setting_lengkap(self.p.get("setting"))
        for k, _ in self.FIELD:
            self.v_set[k].set(str(s.get(k) or ""))
        self.v_set["logo"].set(s.get("logo") or "")
        for k, _ in self.PERSEN_F:
            self.v_set[k].set(f"{float(s.get(k) or 0) * 100:g}".replace(".", ","))
        self.v_set["bulat"].set(f"{float(s.get('bulat') or 1):g}")
        self.cb_daerah.configure(values=[TANPA_DAERAH] + edb.daftar_daerah(self.db))
        self.v_set["daerah"].set(s.get("daerah") if s.get("daerah") in (self.db.get("daerah") or {}) else TANPA_DAERAH)
        for k, _, _ in self.RAP_F:
            self.v_set["rap." + k].set(f"{float(s['rap'].get(k) or 0) * 100:g}".replace(".", ","))
        tg = eh.tanggal(s["jadwal"].get("mulai"))
        self.v_set["jadwal.mulai"].set(tg.strftime("%d/%m/%Y") if tg else "")
        self.v_set["jadwal.unit"].set(s["jadwal"].get("unit") or "Minggu")
        self.v_set["jadwal.periode"].set(str(s["jadwal"].get("periode") or 12))
        for b, ps in zip(self.v_peng, s["pengesahan"]):
            b["tampil"].set(bool(ps.get("tampil")))
            for k in ("jabatan", "nama", "instansi", "nip"):
                b[k].set(ps.get(k) or "")
        self._isi_set = False

    def _setting_berubah(self):
        if self._isi_set or not self.p:
            return
        s = self.p.setdefault("setting", {})
        for k, _ in self.FIELD:
            s[k] = self.v_set[k].get().strip()
        s["logo"] = self.v_set["logo"].get().strip()
        for k, _ in self.PERSEN_F:
            v = angka_id(self.v_set[k].get())
            if v is not None:
                s[k] = v / 100
        v = harga_id(self.v_set["bulat"].get())
        if v is not None and v > 0:
            s["bulat"] = v
        dae = self.v_set["daerah"].get()
        dae = "" if dae == TANPA_DAERAH else dae
        ganti_daerah = dae != (s.get("daerah") or "")
        s["daerah"] = dae
        rap = s.setdefault("rap", {})
        for k, _, _ in self.RAP_F:
            v = angka_id(self.v_set["rap." + k].get())
            if v is not None:
                rap[k] = v / 100
        jd = s.setdefault("jadwal", {})
        tg = eh.tanggal(self.v_set["jadwal.mulai"].get())
        jd["mulai"] = tg.strftime("%Y-%m-%d") if tg else ""
        jd["unit"] = self.v_set["jadwal.unit"].get() or "Minggu"
        v = angka_id(self.v_set["jadwal.periode"].get())
        if v and v >= 1:
            jd["periode"] = int(min(v, eh.MAKS_PERIODE))
        s["pengesahan"] = [{"tampil": b["tampil"].get(), **{k: b[k].get().strip() for k in
                                                              ("jabatan", "nama", "instansi", "nip")}}
                           for b in self.v_peng]
        if s.get("nama") and s["nama"] != self.p.get("nama") and not self.p.get("nama_manual"):
            pass
        self.ubah(segarkan=False)
        if ganti_daerah:
            self._lapis_awal()

    # ------------------------------------------------------------ RAB
    def _tab_rab(self, f):
        kanan = ttk.LabelFrame(f, text="Cari analisa AHSP", padding=8)
        kanan.pack(side="right", fill="y", padx=(10, 0))
        kiri = ttk.Frame(f)
        kiri.pack(side="left", fill="both", expand=True)
        bar = ttk.Frame(kiri)
        bar.pack(fill="x", pady=(0, 6))
        for teks, cmd in (("+ Judul kelompok", lambda: self._tambah_rab(judul=True)),
                          ("+ Item", lambda: self._tambah_rab()), ("+ Item ls", self._tambah_ls),
                          ("Sisip di atas", lambda: self._tambah_rab(sisip=True)),
                          ("Hapus", self._hapus_rab), ("▲", lambda: self._geser_rab(-1)), ("▼", lambda: self._geser_rab(1))):
            ttk.Button(bar, text=teks, command=cmd, width=None if len(teks) > 2 else 3).pack(side="left", padx=(0, 4))
        ttk.Label(kiri, text="Klik dua kali sel untuk mengubah: Uraian, Kode, Satuan, Volume, Harga manual. Baris tanpa "
                             "kode & harga manual = judul kelompok. Pekerjaan yang tidak ada di analisa: '+ Item ls' / "
                             "isi HARGA MANUAL, atau 'Analisa baru…' (panel kanan) untuk menyusun analisanya sendiri.",
                  style="Kecil.TLabel", wraplength=900, justify="left").pack(anchor="w", pady=(0, 4))
        bk, self.tv_rab = tabel(kiri, KOLOM_RAB, tinggi=20, pilih="extended", geser=True)
        bk.pack(fill="both", expand=True)
        self.ed_rab = EditorSel(self.tv_rab, self._kolom_rab, self._simpan_sel_rab)
        self.tv_rab.bind("<Delete>", lambda e: self._hapus_rab())
        self.lbl_rab = ttk.Label(kiri, text="", style="Sub.TLabel")
        self.lbl_rab.pack(anchor="e", pady=(4, 0))
        g = ttk.Frame(kanan)
        g.pack(fill="x")
        self.v_k1, self.v_k2 = tk.StringVar(), tk.StringVar()
        ttk.Label(g, text="Kata kunci 1").grid(row=0, column=0, sticky="w")
        e1 = ttk.Entry(g, textvariable=self.v_k1, width=18)
        e1.grid(row=0, column=1, sticky="ew", padx=4)
        ttk.Label(g, text="Kata kunci 2").grid(row=1, column=0, sticky="w")
        ttk.Entry(g, textvariable=self.v_k2, width=18).grid(row=1, column=1, sticky="ew", padx=4, pady=2)
        for v in (self.v_k1, self.v_k2):
            v.trace_add("write", lambda *_: self._cari_tunda())
        self.lbl_cari = ttk.Label(kanan, text="Ketik kata kunci, mis. beton + kolom.", style="Kecil.TLabel")
        self.lbl_cari.pack(anchor="w", pady=(4, 2))
        bk2, self.tv_cari = tabel(kanan, [("kode", "KODE", 70, "w"), ("nama", "NAMA ANALISA", 190, "w"),
                                          ("sat", "SAT", 38, "center"), ("harga", "HARGA", 78, "e")], tinggi=10)
        bk2.pack(fill="both", expand=True)
        self.tv_cari.bind("<<TreeviewSelect>>", lambda e: self._detail_cari())
        self.tv_cari.bind("<Double-1>", lambda e: self._pakai_analisa(baru=False))
        b2 = ttk.Frame(kanan)
        b2.pack(fill="x", pady=4)
        ttk.Button(b2, text="Pakai ke baris terpilih", command=lambda: self._pakai_analisa(baru=False)).pack(side="left")
        ttk.Button(b2, text="+ Item baru", style="Aksi.TButton", command=lambda: self._pakai_analisa(baru=True)).pack(
            side="left", padx=4)
        b3 = ttk.Frame(kanan)
        b3.pack(fill="x", pady=(0, 4))
        ttk.Button(b3, text="Analisa baru…", command=self._analisa_baru_rab).pack(side="left")
        ttk.Button(b3, text="Edit…", command=self._edit_analisa_rab).pack(side="left", padx=4)
        ttk.Button(b3, text="Duplikat & ubah…", command=lambda: self._edit_dari_cari(salin=True)).pack(side="left")
        self.lbl_det = ttk.Label(kanan, text="", style="Kecil.TLabel", wraplength=380, justify="left")
        self.lbl_det.pack(anchor="w", fill="x")
        self._t_cari = None

    def _kolom_rab(self, iid):
        return BISA_EDIT_RAB

    def _isi_rab(self):
        tv, e = self.tv_rab, self.e
        sel = tv.selection()
        tv.delete(*tv.get_children())
        for x in e.baris:
            b = self.p["rab"][x["i"]]
            man = b.get("manual")
            if x["judul_baris"]:
                vals = ("", x["uraian"], "", "", "", "", rp(sum(y["jumlah"] or 0 for y in e.items
                                                              if y["judul"] == x["uraian"]), 2), "")
                tag = ("judul",)
            elif x["item"]:
                vals = (x["no"], x["uraian"], x["kode"], x["satuan"],
                        rp(x["vol"], 2) if x["vol"] is not None else str(b.get("volume") or ""), rp(x["harga"]),
                        rp(x["jumlah"], 2) if x["jumlah"] is not None else "", rp(man) if man not in (None, "") else "")
                tag = ("merah",) if (x["janggal"] or x["satuan"] == "?") else ()
            else:
                vals = ("", x["uraian"], "", "", "", "", "", "")
                tag = ("redup",)
            tv.insert("", "end", iid=str(x["i"]), values=vals, tags=tag)
        for s in sel:
            if tv.exists(s):
                tv.selection_add(s)
        self.lbl_rab.configure(text=f"JUMLAH  {rp(e.total, 2)}     PPN {pct(e.s['ppn'], 0)}  {rp(e.ppn)}     "
                                    f"TOTAL  {rp(e.total_ppn)}")

    def _simpan_sel_rab(self, iid, kol, teks):
        i = int(iid)
        b = self.p["rab"][i]
        teks = teks.strip()
        if kol == "uraian":
            b["uraian"] = teks
            if getattr(self, "_ls_berikut", None) == i:
                self._ls_berikut = None
                self.tv_rab.after(80, lambda: self.ed_rab.mulai(str(i), "manual"))
        elif kol == "kode":
            b["kode"] = teks
            if teks and teks not in self.e.A:
                hasil = self.e.cari(teks)
                if len(hasil) == 1:
                    b["kode"] = hasil[0]["kode"]
            if b["kode"] and not b.get("uraian") and b["kode"] in self.e.A:
                b["uraian"] = self.e.A[b["kode"]]["nama"]
        elif kol == "vol":
            v = angka_id(teks)
            b["volume"] = v if v is not None else (teks or None)
        elif kol == "sat":
            b["satuan"] = teks
        elif kol == "manual":
            b["manual"] = harga_id(teks) if teks else None
        self.ubah()

    def _tambah_ls(self):
        """Item lump sum: satuan ls, volume 1, harga diisi langsung (harga manual)."""
        pos = self._tambah_rab(isi={"uraian": "", "kode": "", "satuan": "ls", "volume": 1, "manual": 0})
        self.tv_rab.after(60, lambda: self.ed_rab.mulai(str(pos), "uraian"))
        self._ls_berikut = pos

    def _analisa_baru_rab(self):
        sel = self._sel_rab()
        b = self.p["rab"][sel[0]] if sel else None
        uraian = b.get("uraian", "") if b and not (b.get("kode") in self.e.A) else ""
        JendelaAnalisa(self, None, uraian=uraian, pakai=self._pakai_kode_ke_baris)

    def _edit_analisa_rab(self):
        s = self.tv_cari.selection()
        kode = s[0] if s else None
        if not kode:
            sel = self._sel_rab()
            kode = self.p["rab"][sel[0]].get("kode") if sel else None
            kode = kode if kode in self.e.A else None
        if not kode:
            messagebox.showinfo("Edit analisa", "Pilih baris RAB yang berkode AHSP (atau hasil pencarian) dulu.",
                                parent=self.app)
            return
        JendelaAnalisa(self, kode)

    def _edit_dari_cari(self, salin):
        s = self.tv_cari.selection()
        if s:
            JendelaAnalisa(self, s[0], salin=salin, pakai=self._pakai_kode_ke_baris if salin else None)

    def _pakai_kode_ke_baris(self, kode):
        """Dipanggil editor analisa setelah analisa baru disimpan: isi ke baris RAB terpilih / baris baru."""
        sel = self._sel_rab()
        a = self.e.A.get(kode, {})
        if sel and not self.p["rab"][sel[0]].get("kode") and self.p["rab"][sel[0]].get("manual") in (None, ""):
            b = self.p["rab"][sel[0]]
            b["kode"] = kode
            b["uraian"] = b.get("uraian") or a.get("nama", "")
            self.ubah()
            self.tv_rab.selection_set(str(sel[0]))
        else:
            self._tambah_rab(isi={"uraian": a.get("nama", ""), "kode": kode, "volume": None, "manual": None})

    def _sel_rab(self):
        return sorted(int(s) for s in self.tv_rab.selection())

    def _tambah_rab(self, judul=False, sisip=False, isi=None):
        sel = self._sel_rab()
        baris = isi or {"uraian": "KELOMPOK PEKERJAAN BARU" if judul else "", "kode": "", "volume": None,
                        "manual": None}
        if sel:
            pos = sel[0] if sisip else sel[-1] + 1
        else:
            pos = len(self.p["rab"])
        self.p["rab"].insert(pos, baris)
        self.ubah()
        self.tv_rab.selection_set(str(pos))
        self.tv_rab.see(str(pos))
        if not isi:
            self.tv_rab.after(50, lambda: self.ed_rab.mulai(str(pos), "uraian"))
        return pos

    def _hapus_rab(self):
        sel = self._sel_rab()
        if not sel:
            return
        if len(sel) > 1 and not messagebox.askyesno("Hapus", f"Hapus {len(sel)} baris RAB?", parent=self.app):
            return
        for i in reversed(sel):
            del self.p["rab"][i]
        self.ubah()
        if self.p["rab"]:
            j = str(min(sel[0], len(self.p["rab"]) - 1))
            self.tv_rab.selection_set(j)

    def _geser_rab(self, arah):
        sel = self._sel_rab()
        if not sel:
            return
        rab = self.p["rab"]
        if (arah < 0 and sel[0] == 0) or (arah > 0 and sel[-1] >= len(rab) - 1):
            return
        blok = [rab[i] for i in sel]
        for i in reversed(sel):
            del rab[i]
        pos = sel[0] + arah
        for k, b in enumerate(blok):
            rab.insert(pos + k, b)
        self.ubah()
        self.tv_rab.selection_set([str(pos + k) for k in range(len(blok))])

    def _cari_tunda(self):
        if self._t_cari:
            self.induk.after_cancel(self._t_cari)
        self._t_cari = self.induk.after(250, self._cari)

    def _cari(self):
        tv = self.tv_cari
        tv.delete(*tv.get_children())
        if not self.e:
            return
        hasil = self.e.cari(self.v_k1.get(), self.v_k2.get(), batas=400)
        for a in hasil:
            tv.insert("", "end", iid=a["kode"], values=(a["kode"], a["nama"], a["satuan"],
                                                       rp(self.e.harga_satuan(a["kode"]))))
        self.lbl_cari.configure(text=(f"{len(hasil)} hasil" + (" (dibatasi 400)" if len(hasil) >= 400 else ""))
                                if (self.v_k1.get().strip() or self.v_k2.get().strip()) else
                                "Ketik kata kunci, mis. beton + kolom.")

    def _detail_cari(self):
        s = self.tv_cari.selection()
        if not s or not self.e:
            return
        a = self.e.A.get(s[0])
        bl = self.e.biaya_langsung(s[0])
        teks = [f"{a['kode']} — {a['nama']}  (/{a['satuan']})", f"Divisi: {a.get('divisi', '')}"]
        for kh, nama, kat, sat, koef, harga, jml in bl["rinci"][:14]:
            teks.append(f"  {kat[:1]}  {nama[:38]:<38}  {koef:g} {sat}  × {rp(harga)} = {rp(jml)}")
        if len(bl["rinci"]) > 14:
            teks.append(f"  … {len(bl['rinci']) - 14} komponen lain")
        teks.append(f"Biaya langsung {rp(bl['jumlah'], 2)}  →  harga satuan {rp(self.e.harga_satuan(s[0]))}")
        self.lbl_det.configure(text="\n".join(teks))

    def _pakai_analisa(self, baru):
        s = self.tv_cari.selection()
        if not s:
            return
        kode = s[0]
        sel = self._sel_rab()
        if not baru and sel:
            b = self.p["rab"][sel[0]]
            b["kode"] = kode
            if not b.get("uraian") or b.get("uraian") == "KELOMPOK PEKERJAAN BARU":
                b["uraian"] = self.e.A[kode]["nama"]
            b["manual"] = None
            self.ubah()
            self.tv_rab.selection_set(str(sel[0]))
            self.tv_rab.after(50, lambda: self.ed_rab.mulai(str(sel[0]), "vol"))
        else:
            pos = self._tambah_rab(isi={"uraian": self.e.A[kode]["nama"], "kode": kode, "volume": None,
                                        "manual": None})
            self.tv_rab.after(50, lambda: self.ed_rab.mulai(str(pos), "vol"))

    # ------------------------------------------------------------ REKAP
    def _tab_rekap(self, f):
        bk, self.tv_rekap = tabel(f, [("no", "NO", 50, "center"), ("nama", "URAIAN PEKERJAAN (per kelompok)", 520, "w"),
                                      ("jumlah", "JUMLAH (Rp)", 180, "e"), ("bobot", "BOBOT (%)", 110, "e")], tinggi=22)
        bk.pack(fill="both", expand=True)

    def _isi_rekap(self):
        tv, e = self.tv_rekap, self.e
        tv.delete(*tv.get_children())
        for i, k in enumerate(e.kelompok, 1):
            tv.insert("", "end", values=(i, k["nama"], rp(k["jumlah"], 2), pct(k["bobot"])))
        tv.insert("", "end", values=("", "JUMLAH", rp(e.total, 2), pct(1 if e.total else 0)), tags=("total",))
        tv.insert("", "end", values=("", f"PPN {pct(e.s['ppn'], 0)}", rp(e.ppn), ""))
        tv.insert("", "end", values=("", "TOTAL", rp(e.total_ppn), ""), tags=("total",))
        tv.insert("", "end", values=("", "", "", ""))
        tv.insert("", "end", values=("", "KOMPOSISI BIAYA LANGSUNG", "", ""), tags=("judul",))
        kt = e.komp_total or 1
        for lab, k in (("Upah / Tenaga", "Upah"), ("Material / Bahan", "Bahan"), ("Alat / Peralatan", "Alat")):
            tv.insert("", "end", values=("", lab, rp(e.komp[k], 2), pct(e.komp[k] / kt)))
        tv.insert("", "end", values=("", "TOTAL BIAYA LANGSUNG", rp(e.komp_total, 2), ""), tags=("total",))
        tv.insert("", "end", values=("", "Overhead & Profit + item tanpa rincian AHSP", rp(e.total - e.komp_total, 2),
                                     ""))

    # ------------------------------------------------------------ RAP
    def _tab_rap(self, f):
        kol = [("no", "NO", 40, "center"), ("uraian", "URAIAN", 250, "w"), ("sat", "SAT", 46, "center"),
               ("vol", "VOLUME", 76, "e"), ("rab", "JUMLAH RAB", 120, "e"), ("u", "UPAH", 110, "e"),
               ("b", "BAHAN", 110, "e"), ("a", "ALAT", 90, "e"), ("l", "LAIN/SUBKON", 96, "e"),
               ("rap", "JUMLAH RAP", 120, "e"), ("laba", "LABA", 110, "e"), ("margin", "MARGIN", 70, "e")]
        bk, self.tv_rap = tabel(f, kol, tinggi=16, geser=True)
        bk.pack(fill="both", expand=True)
        self.lbl_rap = ttk.Label(f, text="", style="Sub.TLabel", justify="left")
        self.lbl_rap.pack(anchor="w", pady=(6, 0))

    def _isi_rap(self):
        tv, e = self.tv_rap, self.e
        tv.delete(*tv.get_children())
        tgt = e.s["rap"]["target"]
        for x in e.baris:
            if x["judul_baris"]:
                g = [y for y in e.items if y["judul"] == x["uraian"]]
                s = {k: sum(y[k] for y in g) for k in ("rab", "rap_u", "rap_b", "rap_a", "rap_l", "rap", "laba")}
                tv.insert("", "end", values=("", x["uraian"], "", "", rp(s["rab"]), rp(s["rap_u"]), rp(s["rap_b"]),
                                             rp(s["rap_a"]), rp(s["rap_l"]), rp(s["rap"]), rp(s["laba"]),
                                             pct(s["laba"] / s["rab"], 1) if s["rab"] else ""), tags=("judul",))
            elif x["item"]:
                buruk = x["laba"] < 0 or (x["margin"] is not None and x["margin"] < tgt)
                tv.insert("", "end", values=(x["no"], x["uraian"], x["satuan"], rp(x["vol"], 2), rp(x["rab"]),
                                             rp(x["rap_u"]), rp(x["rap_b"]), rp(x["rap_a"]), rp(x["rap_l"]),
                                             rp(x["rap"]), rp(x["laba"]), pct(x["margin"], 1) if x["margin"] is not None
                                             else ""), tags=("merah",) if buruk else ())
        t, r = e.rap, e.s["rap"]
        tv.insert("", "end", values=("", "JUMLAH BIAYA LANGSUNG", "", "", rp(t["rab"]), rp(t["rap_u"]), rp(t["rap_b"]),
                                     rp(t["rap_a"]), rp(t["rap_l"]), rp(t["rap"]), rp(t["laba_langsung"]),
                                     pct(t["laba_langsung"] / t["rab"], 1) if t["rab"] else ""), tags=("total",))
        self.lbl_rap.configure(text=(
            f"Overhead pelaksanaan {pct(r['ohp'], 0)}: {rp(t['overhead'])}     Cadangan risiko {pct(r['risk'], 0)}: "
            f"{rp(t['risiko'])}     TOTAL RAP: {rp(t['total_rap'], 2)}\n"
            f"Nilai RAB: {rp(t['nilai_rab'], 2)}     LABA KOTOR: {rp(t['laba'], 2)}     MARGIN: "
            f"{pct(t['margin'] or 0)}     →  {t['status_teks']}\n"
            f"Sumber laba: O&P tertanam di RAB {rp(t['ohp'])}  +  efisiensi pelaksanaan {rp(t['efisiensi'])}  −  "
            f"overhead {rp(t['overhead'])}  −  risiko {rp(t['risiko'])}  =  {rp(t['rekon'])}"))

    # ------------------------------------------------------------ KEBUTUHAN
    def _tab_kebutuhan(self, f):
        bar = ttk.Frame(f)
        bar.pack(fill="x", pady=(0, 6))
        self.v_keb = tk.StringVar(value="Semua")
        ttk.Label(bar, text="Tampilkan").pack(side="left")
        cb = ttk.Combobox(bar, textvariable=self.v_keb, values=["Semua", "Upah", "Bahan", "Alat"], width=10,
                          state="readonly")
        cb.pack(side="left", padx=6)
        cb.bind("<<ComboboxSelected>>", lambda e: self._isi_kebutuhan())
        ttk.Label(bar, text="Volume = kebutuhan KOTOR sesuai koefisien AHSP (belum termasuk susut / sisa potongan).",
                  style="Kecil.TLabel").pack(side="left", padx=10)
        bk, self.tv_keb = tabel(f, [("no", "NO", 44, "center"), ("kode", "KODE", 80, "w"),
                                    ("nama", "NAMA KOMPONEN", 360, "w"), ("kat", "KATEGORI", 80, "center"),
                                    ("sat", "SAT", 60, "center"), ("keb", "KEBUTUHAN", 120, "e"),
                                    ("harga", "HARGA SAT.", 110, "e"), ("jml", "JUMLAH (Rp)", 140, "e")], tinggi=19)
        bk.pack(fill="both", expand=True)
        self.lbl_keb = ttk.Label(f, text="", style="Sub.TLabel")
        self.lbl_keb.pack(anchor="w", pady=(6, 0))

    def _isi_kebutuhan(self):
        tv, e = self.tv_keb, self.e
        tv.delete(*tv.get_children())
        f = self.v_keb.get()
        for i, z in enumerate(e.kebutuhan, 1):
            if f != "Semua" and z["kategori"] != f:
                continue
            tv.insert("", "end", values=(i, z["kode"], z["nama"], z["kategori"], z["satuan"], rp(z["kebutuhan"], 4),
                                         rp(z["harga"]), rp(z["jumlah"], 2)), tags=("merah",) if z["harga"] <= 0 else ())
        kt = e.kebutuhan_total
        tot = sum(kt.values())
        cocok = "COCOK dengan biaya langsung REKAP" if abs(tot - e.komp_total) < 1 else \
            f"BEDA dengan biaya langsung REKAP ({rp(e.komp_total, 2)})"
        self.lbl_keb.configure(text=f"Upah {rp(kt['Upah'], 2)}     Bahan {rp(kt['Bahan'], 2)}     Alat {rp(kt['Alat'], 2)}"
                                    f"     TOTAL {rp(tot, 2)}  —  {cocok}")

    # ------------------------------------------------------------ ANALISA
    def _tab_analisa(self, f):
        ttk.Label(f, text="Rincian analisa AHSP yang dipakai di RAB (klik ▸ untuk membuka komponen).",
                  style="Kecil.TLabel").pack(anchor="w", pady=(0, 6))
        bk, self.tv_ana = tabel(f, [("kode", "KODE", 110, "w"), ("nama", "URAIAN ANALISA / KOMPONEN", 420, "w"),
                                    ("sat", "SAT", 60, "center"), ("koef", "KOEFISIEN", 90, "e"),
                                    ("harga", "HARGA SAT.", 120, "e"), ("jml", "JUMLAH (Rp)", 130, "e")],
                                tinggi=21, tree=True)
        bk.pack(fill="both", expand=True)

    def _isi_analisa(self):
        tv, e = self.tv_ana, self.e
        tv.delete(*tv.get_children())
        oh = float(e.s.get("oh") or 0)
        for a in e.analisa_dipakai:
            bl = e.biaya_langsung(a["kode"])
            ind = tv.insert("", "end", values=(a["kode"], a["nama"], a["satuan"], "", rp(e.harga_satuan(a["kode"])), ""),
                            tags=("judul",))
            for kh, nama, kat, sat, koef, harga, jml in bl["rinci"]:
                tv.insert(ind, "end", values=(kh, f"[{kat[:1]}] {nama}", sat, f"{koef:g}".replace(".", ","),
                                              rp(harga, 2), rp(jml, 2)))
            tv.insert(ind, "end", values=("", "Jumlah biaya langsung", "", "", "", rp(bl["jumlah"], 2)))
            tv.insert(ind, "end", values=("", f"Overhead & Profit {pct(oh, 0)}", "", "", "", rp(bl["jumlah"] * oh, 2)))
            tv.insert(ind, "end", values=("", "Harga satuan (dibulatkan)", "", "", "", rp(e.harga_satuan(a["kode"]))),
                      tags=("total",))

    # ------------------------------------------------------------ JADWAL
    def _tab_jadwal(self, f):
        bar = ttk.Frame(f)
        bar.pack(fill="x", pady=(0, 6))
        ttk.Label(bar, text="Klik dua kali MULAI / DURASI untuk mengatur sendiri (kosong = otomatis: berurutan, durasi "
                            "sebanding bobot). Periode & tanggal mulai diatur di tab Setting.",
                  style="Kecil.TLabel").pack(side="left")
        ttk.Button(bar, text="Kembalikan otomatis", command=self._jadwal_otomatis).pack(side="right")
        self.bk_jad = ttk.Frame(f)
        self.bk_jad.pack(fill="both", expand=True)
        self.tv_jad = None
        self.cv_jad = tk.Canvas(f, height=200, highlightthickness=0)
        self.cv_jad.pack(fill="x", pady=(6, 0))
        self.lbl_jad = ttk.Label(f, text="", style="Sub.TLabel")
        self.lbl_jad.pack(anchor="w")
        self._n_jad = None

    def _bangun_tv_periode(self, wadah, attr, n, kolom_awal, tinggi):
        lama = getattr(self, attr)
        if lama is not None and getattr(self, "_n_" + attr) == n:
            return lama
        for w in wadah.winfo_children():
            w.destroy()
        kol = kolom_awal + [(f"p{p}", str(p), 60, "center") for p in range(1, n + 1)]
        bk, tv = tabel(wadah, kol, tinggi=tinggi, geser=True)
        bk.pack(fill="both", expand=True)
        setattr(self, attr, tv)
        setattr(self, "_n_" + attr, n)
        return tv

    def _isi_jadwal(self):
        e = self.e
        n = e.n_periode
        tv = self._bangun_tv_periode(self.bk_jad, "tv_jad", n,
                                     [("no", "NO", 36, "center"), ("nama", "KELOMPOK PEKERJAAN", 260, "w"),
                                      ("bobot", "BOBOT", 70, "e"), ("mulai", "MULAI", 56, "center"),
                                      ("durasi", "DURASI", 60, "center")], 9)
        if not hasattr(tv, "_ed"):
            tv._ed = EditorSel(tv, lambda iid: ("mulai", "durasi") if iid.startswith("g") else (), self._simpan_jadwal)
        for p, lab in enumerate(e.label_periode, 1):
            tv.heading(f"p{p}", text=lab or str(p))
        tv.delete(*tv.get_children())
        for i, b in enumerate(e.jadwal):
            tv.insert("", "end", iid=f"g{i}", values=(i + 1, b["nama"], pct(b["bobot"]),
                                                      f"{b['mulai']}" + ("*" if b["atur"] else ""), b["durasi"],
                                                      *[("■ " + f"{v * 100:.1f}".replace(".", ",")) if v else ""
                                                        for v in b["periode"]]))
        tv.insert("", "end", values=("", "RENCANA PER PERIODE", "", "", "", *[pct(v, 1) for v in e.rencana]),
                  tags=("total",))
        tv.insert("", "end", values=("", "KUMULATIF RENCANA", "", "", "", *[pct(v, 1) for v in e.rencana_kum]),
                  tags=("total",))
        tv.insert("", "end", values=("", "KUMULATIF (juta Rp)", "", "", "",
                                     *[rp(v / 1e6, 1) for v in e.rencana_rp]))
        self.lbl_jad.configure(text=e.jadwal_status + "   (* = diatur sendiri)")
        self.cv_jad.after(50, lambda: kurva(self.cv_jad, e.label_periode,
                                            [("Rencana", e.rencana_kum, "#1F6FEB", False)], "Kurva-S rencana"))

    def _simpan_jadwal(self, iid, kol, teks):
        i = int(iid[1:])
        nama = self.e.jadwal[i]["nama"]
        v = angka_id(teks)
        atur = self.p.setdefault("jadwal", {}).setdefault(nama, {})
        atur[kol] = int(v) if v and v >= 1 else None
        if not atur.get("mulai") and not atur.get("durasi"):
            self.p["jadwal"].pop(nama, None)
        self.ubah()

    def _jadwal_otomatis(self):
        if self.p.get("jadwal") and messagebox.askyesno("Jadwal", "Hapus semua pengaturan MULAI / DURASI dan kembali "
                                                        "ke jadwal otomatis?", parent=self.app):
            self.p["jadwal"] = {}
            self.ubah()

    # ------------------------------------------------------------ PROGRES
    def _tab_progres(self, f):
        ttk.Label(f, text="Isi persen penyelesaian KUMULATIF tiap kelompok per periode (ketik 60 untuk 60%). Sel kosong "
                          "mengikuti periode sebelumnya. Klik dua kali sel periode untuk mengisi.",
                  style="Kecil.TLabel").pack(anchor="w", pady=(0, 6))
        self.bk_prog = ttk.Frame(f)
        self.bk_prog.pack(fill="both", expand=True)
        self.tv_prog = None
        self.cv_prog = tk.Canvas(f, height=200, highlightthickness=0)
        self.cv_prog.pack(fill="x", pady=(6, 0))
        self.lbl_prog = ttk.Label(f, text="", style="Sub.TLabel")
        self.lbl_prog.pack(anchor="w")

    def _isi_progres(self):
        e = self.e
        n = e.n_periode
        tv = self._bangun_tv_periode(self.bk_prog, "tv_prog", n,
                                     [("no", "NO", 36, "center"), ("nama", "KELOMPOK PEKERJAAN", 240, "w"),
                                      ("bobot", "BOBOT", 64, "e"), ("renc", "RENCANA", 70, "e"),
                                      ("real", "REALISASI", 76, "e"), ("dev", "DEVIASI", 70, "e")], 9)
        if not hasattr(tv, "_ed"):
            tv._ed = EditorSel(tv, lambda iid: tuple(f"p{p}" for p in range(1, self.e.n_periode + 1))
                               if iid.startswith("g") else (), self._simpan_progres)
        for p, lab in enumerate(e.label_periode, 1):
            tv.heading(f"p{p}", text=lab or str(p))
        tv.delete(*tv.get_children())
        for i, g in enumerate(e.progres):
            sel = []
            for p in range(1, n + 1):
                v = g["isian"].get(str(p))
                if v not in (None, ""):
                    sel.append(f"{float(v):g}".replace(".", ","))
                elif g["real"][p - 1] is not None and p <= e.p_lapor:
                    sel.append(f"({g['real'][p - 1] * 100:g})".replace(".", ","))
                else:
                    sel.append("")
            tv.insert("", "end", iid=f"g{i}", values=(i + 1, g["nama"], pct(g["bobot"]), pct(g["rencana"], 1),
                                                      pct(g["realisasi"], 1), pct(g["deviasi"], 1), *sel),
                      tags=("merah",) if g["deviasi"] < -0.0005 else ())
        tv.insert("", "end", values=("", "RENCANA KUMULATIF", "", "", "", "", *[pct(v, 1) for v in e.rencana_kum]),
                  tags=("total",))
        tv.insert("", "end", values=("", "REALISASI KUMULATIF", "", "", "", "",
                                     *[pct(v, 1) if v is not None else "" for v in e.real_kum]), tags=("total",))
        tv.insert("", "end", values=("", "DEVIASI", "", "", "", "",
                                     *[pct(v, 1) if v is not None else "" for v in e.deviasi]))
        tv.insert("", "end", values=("", "NILAI PRESTASI (juta Rp)", "", "", "", "",
                                     *[rp(v / 1e6, 1) if v is not None else "" for v in e.prestasi]))
        r = e.ringkas_progres
        self.lbl_prog.configure(text=f"Periode laporan {e.p_lapor or '-'}:  rencana {pct(r['rencana'])}  ·  realisasi "
                                     f"{pct(r['realisasi'])}  ·  deviasi {pct(r['deviasi'])}  ·  prestasi "
                                     f"{rp(r['prestasi'])}  ·  sisa {rp(r['sisa'])}  —  {e.progres_status}")
        self.cv_prog.after(50, lambda: kurva(self.cv_prog, e.label_periode,
                                             [("Rencana", e.rencana_kum, "#1F6FEB", False),
                                              ("Realisasi", e.real_kum, "#D92D20", True)],
                                             "Kurva-S rencana vs realisasi"))

    def _simpan_progres(self, iid, kol, teks):
        i = int(iid[1:])
        nama = self.e.progres[i]["nama"]
        p = kol[1:]
        t = teks.strip().strip("()")
        isi = self.p.setdefault("progres", {}).setdefault(nama, {})
        v = angka_id(t)
        if v is None or teks.strip().startswith("("):
            isi.pop(p, None)
        else:
            isi[p] = max(0.0, min(100.0, v))
        if not isi:
            self.p["progres"].pop(nama, None)
        self.ubah()

    # ------------------------------------------------------------ DATABASE
    def _tab_database(self, f):
        atas = ttk.LabelFrame(f, text="Database AHSP (dipakai semua proyek estimasi; isi sekali, bisa diganti)",
                              padding=8)
        atas.pack(fill="x")
        self.lbl_db = ttk.Label(atas, text="", style="Sub.TLabel", justify="left")
        self.lbl_db.pack(anchor="w")
        b = ttk.Frame(atas)
        b.pack(fill="x", pady=(6, 0))
        ttk.Button(b, text="Impor database AHSP (Excel)…", style="Aksi.TButton", command=self._impor_db).pack(side="left")
        ttk.Button(b, text="Impor harga (ke daftar terpilih)…", command=self._impor_harga).pack(side="left", padx=6)
        ttk.Button(b, text="Ekspor database ke Excel…", command=self._ekspor_db).pack(side="left")
        ttk.Button(b, text="Template kosong…", command=self._template_db).pack(side="left", padx=6)
        ttk.Label(atas, text="Format impor: workbook dengan tabel HARGA (KODE, KATEGORI, NAMA KOMPONEN, SATUAN, HARGA), "
                             "ANALISA (KODE AHSP, NAMA ANALISA, DIVISI, KELOMPOK, SATUAN) dan DETAIL (KODE AHSP, KODE "
                             "HARGA, KOMPONEN, KATEGORI, SATUAN, KOEFISIEN) — nama sheet bebas.",
                  style="Kecil.TLabel", wraplength=1000, justify="left").pack(anchor="w", pady=(6, 0))
        self.nb_db = ttk.Notebook(f)
        self.nb_db.pack(fill="both", expand=True, pady=(8, 0))
        fh, fa = ttk.Frame(self.nb_db), ttk.Frame(self.nb_db)
        self.nb_db.add(fh, text=" Harga upah / bahan / alat ")
        self.nb_db.add(fa, text=" Daftar analisa ")
        self.nb_db._seg.configure(command=lambda n: (self.nb_db._pilih_nama(n), self._isi_database()))
        # --- harga
        lp = ttk.Frame(fh)
        lp.pack(fill="x", pady=(0, 6))
        ttk.Label(lp, text="Daftar harga").pack(side="left")
        self.v_lapis = tk.StringVar(value=LAPIS_DASAR)
        self.cb_lapis = ttk.Combobox(lp, textvariable=self.v_lapis, values=[LAPIS_DASAR, LAPIS_PROYEK], width=34,
                                     state="readonly")
        self.cb_lapis.pack(side="left", padx=6)
        self.cb_lapis.bind("<<ComboboxSelected>>", lambda e: self._pilih_lapis(self.v_lapis.get()))
        ttk.Button(lp, text="+ Daerah baru…", command=self._daerah_baru).pack(side="left", padx=(6, 0))
        ttk.Button(lp, text="Ganti nama…", command=self._ganti_nama_daerah).pack(side="left", padx=(6, 0))
        ttk.Button(lp, text="Hapus daerah", command=self._hapus_daerah).pack(side="left", padx=(6, 0))
        ttk.Button(lp, text="Kosongkan isian…", command=self._kosongkan_lapis).pack(side="left", padx=(6, 0))
        self.lbl_lapis = ttk.Label(fh, text="", style="Kecil.TLabel", wraplength=1100, justify="left")
        self.lbl_lapis.pack(anchor="w", pady=(0, 4))
        tengah = ttk.Frame(fh)
        tengah.pack(fill="x", pady=(0, 4))
        ttk.Label(tengah, text="Cari").pack(side="left")
        self.v_cari_h = tk.StringVar()
        ttk.Entry(tengah, textvariable=self.v_cari_h, width=24).pack(side="left", padx=6)
        self.v_kat_h = tk.StringVar(value="Semua")
        cb = ttk.Combobox(tengah, textvariable=self.v_kat_h, values=["Semua", "Upah", "Bahan", "Alat"], width=12,
                          state="readonly")
        cb.pack(side="left")
        self.v_filter_h = tk.StringVar(value="Semua komponen")
        cb2 = ttk.Combobox(tengah, textvariable=self.v_filter_h, values=["Semua komponen", "Dipakai proyek ini",
                                                                        "Belum berharga (dipakai proyek)",
                                                                        "Buatan sendiri",
                                                                        "Beda dari harga dasar"],
                           width=26, state="readonly")
        cb2.pack(side="left", padx=6)
        for w in (cb, cb2):
            w.bind("<<ComboboxSelected>>", lambda e: self._isi_database())
        self.v_cari_h.trace_add("write", lambda *_: self.induk.after(250, self._isi_database))
        ttk.Button(tengah, text="Hapus", command=self._hapus_harga).pack(side="right")
        ttk.Button(tengah, text="+ Komponen baru…", style="Aksi.TButton",
                   command=lambda: KomponenBaru(self, lambda k: self._isi_database())).pack(side="right", padx=6)
        ttk.Label(fh, text="Klik dua kali sel untuk mengubah KATEGORI, NAMA, SATUAN (semua proyek) atau HARGA (di daftar "
                           "harga terpilih; di daerah / proyek, kosongkan sel = kembali ke harga dasar). Kolom BERLAKU = "
                           "harga yang dipakai proyek yang sedang dibuka.", style="Kecil.TLabel",
                  wraplength=1100).pack(anchor="w", pady=(0, 4))
        bk, self.tv_h = tabel(fh, [("kode", "KODE", 80, "w"), ("kat", "KATEGORI", 80, "center"),
                                   ("nama", "NAMA KOMPONEN", 300, "w"), ("sat", "SATUAN", 66, "center"),
                                   ("dasar", "HARGA DASAR", 110, "e"), ("harga", "HARGA (Rp)", 118, "e"),
                                   ("laku", "BERLAKU", 110, "e"), ("pakai", "DIPAKAI", 66, "e")], tinggi=13)
        self.tv_h.tag_configure("timpa", foreground="#1F6FEB")
        bk.pack(fill="both", expand=True)
        self.ed_h = EditorSel(self.tv_h, ("kat", "nama", "sat", "harga"), self._simpan_harga)
        # --- analisa
        ta = ttk.Frame(fa)
        ta.pack(fill="x", pady=(0, 4))
        ttk.Label(ta, text="Cari").pack(side="left")
        self.v_cari_a = tk.StringVar()
        ttk.Entry(ta, textvariable=self.v_cari_a, width=30).pack(side="left", padx=6)
        self.v_cari_a.trace_add("write", lambda *_: self.induk.after(300, self._isi_daftar_analisa))
        self.v_buatan_a = tk.BooleanVar(value=False)
        ttk.Checkbutton(ta, text="Hanya buatan / ubahan saya", variable=self.v_buatan_a,
                        command=self._isi_daftar_analisa).pack(side="left", padx=6)
        for teks, cmd, gaya in (("Hapus", self._hapus_analisa, "TButton"),
                                ("Duplikat & ubah…", lambda: self._buka_analisa(salin=True), "TButton"),
                                ("Edit…", lambda: self._buka_analisa(), "TButton"),
                                ("+ Analisa baru…", lambda: JendelaAnalisa(self, None), "Aksi.TButton")):
            ttk.Button(ta, text=teks, command=cmd, style=gaya).pack(side="right", padx=(6, 0))
        bk, self.tv_a = tabel(fa, [("kode", "KODE", 100, "w"), ("nama", "NAMA ANALISA", 470, "w"),
                                   ("sat", "SAT", 60, "center"), ("divisi", "DIVISI", 200, "w"),
                                   ("n", "KOMPONEN", 80, "center"), ("harga", "HARGA SATUAN", 120, "e")], tinggi=13)
        bk.pack(fill="both", expand=True)
        self.tv_a.bind("<Double-1>", lambda e: self._buka_analisa())
        self.tv_a.tag_configure("buatan", foreground="#1F6FEB")

    def _info_db(self):
        r = edb.ringkas(self.db)
        if not r["analisa"]:
            return "Database AHSP masih KOSONG. Klik 'Impor database AHSP (Excel)…' lalu pilih workbook AHSP Anda."
        return (f"{r['analisa']:,} analisa  ·  {r['harga']:,} komponen harga  ·  {r['tanpa_harga']:,} komponen dipakai "
                f"analisa belum berharga  ·  {r['daerah']} daftar harga daerah\nSumber: {r['sumber']}  ·  diimpor "
                f"{r['diimpor']}").replace(",", ".")

    def _isi_database(self):
        self.lbl_db.configure(text=self._info_db())
        self._info_lapis()
        tv = self.tv_h
        tv.delete(*tv.get_children())
        cari = self.v_cari_h.get().strip().lower()
        kat = self.v_kat_h.get()
        filt = self.v_filter_h.get()
        pakai = {z["kode"] for z in self.e.kebutuhan} if self.e else set()
        n = 0
        for h in self.db.get("harga", []):
            if kat != "Semua" and h["kategori"] != kat:
                continue
            if cari and cari not in h["nama"].lower() and cari not in h["kode"].lower():
                continue
            if filt.startswith("Dipakai") and h["kode"] not in pakai:
                continue
            if filt.startswith("Belum") and (h["kode"] not in pakai or h.get("harga")):
                continue
            if filt.startswith("Buatan") and not h.get("buatan"):
                continue
            if filt.startswith("Beda") and self.harga_lapis(h["kode"]) is None and (
                    not self.e or self.e.sumber_harga(h["kode"]) == "dasar"):
                continue
            tv.insert("", "end", iid=h["kode"], values=self._nilai_h(h),
                      tags=self._tag_h(h, pakai))
            n += 1
            if n >= 3000:
                break
        if self.nb_db.index() == 1:
            self._isi_daftar_analisa()

    # --- daftar harga (dasar / daerah / khusus proyek)
    def _nilai_h(self, h):
        lap = self.harga_lapis(h["kode"])
        laku = self.e.harga_komp(h["kode"]) if self.e else float(h.get("harga") or 0)
        return (h["kode"], h["kategori"], h["nama"], h["satuan"], rp(h.get("harga")) if h.get("harga") else "",
                rp(lap) if lap is not None else "", rp(laku) if laku else "", f"{h.get('dipakai', 0)}×")

    def _tag_h(self, h, pakai):
        if self.e and h["kode"] in pakai and not self.e.harga_komp(h["kode"]):
            return ("merah",)
        return ("timpa",) if (self.e and self.e.sumber_harga(h["kode"]) != "dasar") else ()

    def _daerah_lapis(self):
        return self.lapis[len(AWAL_DAERAH):] if self.lapis.startswith(AWAL_DAERAH) else None

    def harga_lapis(self, kode):
        """Harga di daftar harga terpilih (None = tidak diisi / ikut harga di bawahnya)."""
        if self.lapis == LAPIS_PROYEK:
            v = (self.p or {}).get("harga", {}).get(kode)
        elif self._daerah_lapis() is not None:
            v = (self.db.get("daerah") or {}).get(self._daerah_lapis(), {}).get(kode)
        else:
            h = next((x for x in self.db["harga"] if x["kode"] == kode), None)
            v = h.get("harga") if h else None
        return float(v) if v not in (None, "") else None

    def set_harga(self, kode, v):
        """Simpan harga komponen ke daftar harga terpilih; v None = hapus isian (daerah / proyek)."""
        dae = self._daerah_lapis()
        if self.lapis == LAPIS_PROYEK:
            if not self.p:
                return
            hp = self.p.setdefault("harga", {})
            if v is None:
                hp.pop(kode, None)
            else:
                hp[kode] = v
            self.ubah(segarkan=False)
        elif dae is not None:
            edb.set_harga_daerah(self.db, dae, kode, v)
            self._simpan_db()
        else:
            h = next((x for x in self.db["harga"] if x["kode"] == kode), None)
            if h is None:
                return
            h["harga"] = v or 0.0
            h["diubah"] = True
            self._simpan_db()

    def nama_lapis(self):
        return ("harga dasar (semua proyek)" if self.lapis == LAPIS_DASAR else
                "harga khusus proyek ini" if self.lapis == LAPIS_PROYEK else f"harga daerah {self._daerah_lapis()}")

    def _lapis_awal(self):
        """Saat proyek dibuka / daerahnya diganti: daftar harga yang diedit = daerah proyek (bila ada)."""
        dae = self.e.daerah if self.e else ""
        self._pilih_lapis(AWAL_DAERAH + dae if dae else LAPIS_DASAR, isi=False)

    def _pilih_lapis(self, nilai, isi=True):
        nilai = nilai if (nilai in (LAPIS_DASAR, LAPIS_PROYEK) or (nilai.startswith(AWAL_DAERAH) and nilai[
            len(AWAL_DAERAH):] in (self.db.get("daerah") or {}))) else LAPIS_DASAR
        self.lapis = nilai
        try:
            self.cb_lapis.configure(values=[LAPIS_DASAR] + [AWAL_DAERAH + d for d in edb.daftar_daerah(self.db)] +
                                    [LAPIS_PROYEK])
            self.v_lapis.set(nilai)
            self.tv_h.heading("harga", text=("HARGA DASAR" if nilai == LAPIS_DASAR else "HARGA PROYEK" if
                                             nilai == LAPIS_PROYEK else "HARGA DAERAH")[:16])
            self._info_lapis()
        except (AttributeError, tk.TclError):
            pass
        if isi:
            self._isi_database()

    def _info_lapis(self):
        dae = self._daerah_lapis()
        e = self.e
        pakai = f"Proyek terbuka memakai: {e.daerah or 'harga dasar'}" + (
            f" + {len(self.p.get('harga') or {})} harga khusus proyek" if self.p and self.p.get("harga") else "") \
            if e else ""
        if self.lapis == LAPIS_DASAR:
            t = "Mengedit HARGA DASAR — berlaku untuk semua proyek, kecuali yang ditimpa harga daerah / khusus proyek."
        elif self.lapis == LAPIS_PROYEK:
            t = (f"Mengedit HARGA KHUSUS PROYEK '{(self.p or {}).get('nama', '')}' — menimpa harga daerah & harga "
                 f"dasar hanya di proyek ini ({len((self.p or {}).get('harga') or {})} komponen diisi).")
        else:
            n = len((self.db.get("daerah") or {}).get(dae) or {})
            t = (f"Mengedit HARGA DAERAH '{dae}' ({n} komponen diisi; sisanya ikut harga dasar). Dipakai proyek yang "
                 "memilih daerah ini di tab Setting.")
            if e and e.daerah != dae:
                t += "  (Proyek yang sedang dibuka TIDAK memakai daerah ini.)"
        self.lbl_lapis.configure(text=f"{t}\n{pakai}")

    def _daerah_baru(self):
        if not self.db.get("harga"):
            messagebox.showwarning("Daerah", "Impor database AHSP dulu.", parent=self.app)
            return
        nama = self._tanya("Daerah baru", "Nama daerah / daftar harga (mis. 'Kab. X 2026'):")
        if not nama:
            return
        salin = self._daerah_lapis()
        if salin and not messagebox.askyesno("Daerah baru", f"Salin isian harga dari daerah '{salin}'?\n\n"
                                             "Tidak = mulai kosong (semua ikut harga dasar).", parent=self.app):
            salin = None
        dibuat = edb.daerah_baru(self.db, nama, salin)
        if not dibuat:
            messagebox.showwarning("Daerah", "Nama kosong atau sudah dipakai.", parent=self.app)
            return
        edb.simpan(self.folder, self.db)
        self._isi_setting()
        self._pilih_lapis(AWAL_DAERAH + dibuat)
        if self.p and not (self.p.get("setting") or {}).get("daerah") and messagebox.askyesno(
                "Daerah baru", f"Pakai daerah '{dibuat}' untuk proyek yang sedang dibuka?", parent=self.app):
            self.p.setdefault("setting", {})["daerah"] = dibuat
            self._isi_setting()
            self.ubah()
            self._pilih_lapis(AWAL_DAERAH + dibuat)

    def _ganti_nama_daerah(self):
        dae = self._daerah_lapis()
        if dae is None:
            messagebox.showinfo("Daerah", "Pilih daftar harga daerah dulu.", parent=self.app)
            return
        baru = self._tanya("Ganti nama daerah", "Nama baru:", dae)
        if not baru or baru == dae:
            return
        if not edb.ganti_nama_daerah(self.db, dae, baru):
            messagebox.showwarning("Daerah", "Nama kosong atau sudah dipakai.", parent=self.app)
            return
        baru = " ".join(baru.split())
        edb.simpan(self.folder, self.db)
        n = self._ganti_daerah_proyek(dae, baru)
        self._isi_setting()
        self.hitung()
        self._pilih_lapis(AWAL_DAERAH + baru)
        if n:
            messagebox.showinfo("Daerah", f"{n} proyek ikut memakai nama daerah baru.", parent=self.app)

    def _ganti_daerah_proyek(self, lama, baru):
        """Perbarui setting 'daerah' di semua proyek yang memakai daerah lama. -> jumlah proyek."""
        n = 0
        for x in self.gudang.daftar():
            d = self.p if x["id"] == self.pid else self.gudang.baca(x["id"])
            if d and (d.get("setting") or {}).get("daerah") == lama:
                d["setting"]["daerah"] = baru
                if x["id"] != self.pid:
                    self.gudang.tulis(x["id"], d)
                n += 1
        if self.pid:
            self.simpan_sekarang()
        return n

    def _hapus_daerah(self):
        dae = self._daerah_lapis()
        if dae is None:
            messagebox.showinfo("Daerah", "Pilih daftar harga daerah dulu.", parent=self.app)
            return
        pakai = [x["nama"] for x in self.gudang.daftar() if
                 ((self.p if x["id"] == self.pid else self.gudang.baca(x["id"])) or {}).get("setting", {}).get(
                     "daerah") == dae]
        teks = f"Hapus daftar harga daerah '{dae}'?"
        if pakai:
            teks += (f"\n\nDipakai {len(pakai)} proyek ({', '.join(pakai[:4])}); proyek tersebut kembali memakai "
                     "harga dasar.")
        if not messagebox.askyesno("Hapus daerah", teks, icon="warning", parent=self.app):
            return
        edb.hapus_daerah(self.db, dae)
        edb.simpan(self.folder, self.db)
        self._ganti_daerah_proyek(dae, "")
        self._isi_setting()
        self.hitung()
        self._pilih_lapis(LAPIS_DASAR)

    def _kosongkan_lapis(self):
        dae = self._daerah_lapis()
        if self.lapis == LAPIS_DASAR:
            messagebox.showinfo("Kosongkan", "Harga dasar tidak bisa dikosongkan sekaligus. Pilih daftar harga daerah "
                                "atau 'Khusus proyek ini'.", parent=self.app)
            return
        if not messagebox.askyesno("Kosongkan", f"Hapus semua isian {self.nama_lapis()}? Semua komponen kembali ke "
                                   "harga di bawahnya (daerah / dasar).", icon="warning", parent=self.app):
            return
        if dae is not None:
            self.db["daerah"][dae] = {}
            self._simpan_db()
        elif self.p is not None:
            self.p["harga"] = {}
            self.ubah(segarkan=False)
        self._pilih_lapis(self.lapis)

    def _simpan_harga(self, iid, kol, teks):
        h = next((x for x in self.db["harga"] if x["kode"] == iid), None)
        if h is None:
            return
        teks = teks.strip()
        if kol == "harga":
            v = harga_id(teks)
            if self.lapis != LAPIS_DASAR and (v is None or v <= 0):
                v = None  # kosong / 0 di daerah / proyek = ikut harga dasar
            self.set_harga(iid, v)
            pakai = {z["kode"] for z in self.e.kebutuhan} if self.e else set()
            self.tv_h.item(iid, values=self._nilai_h(h), tags=self._tag_h(h, pakai))
            self._info_lapis()
            self._label()
            return
        elif kol == "kat":
            k = edb.kategori(teks)
            if not k:
                messagebox.showwarning("Kategori", "Isi Upah, Bahan, atau Alat.", parent=self.app)
                return
            h["kategori"] = k
        elif kol == "nama" and teks:
            h["nama"] = teks
        elif kol == "sat":
            h["satuan"] = teks
        h["diubah"] = True
        self._simpan_db()
        self.tv_h.item(iid, values=self._nilai_h(h))

    def _simpan_db(self):
        """Simpan database, perbarui nama/kategori komponen di rincian analisa, hitung ulang proyek."""
        peta = {h["kode"]: h for h in self.db["harga"]}
        for a in self.db["analisa"]:
            for k in a["komponen"]:
                h = peta.get(k[0])
                if h:
                    k[2], k[3], k[4] = h["kategori"], h["nama"], h["satuan"]
        edb.hitung_dipakai(self.db)
        edb.simpan(self.folder, self.db)
        self.hitung()

    def _hapus_harga(self):
        s = self.tv_h.selection()
        if not s:
            return
        kode = s[0]
        pakai = edb.pemakai_harga(self.db, kode)
        if pakai:
            messagebox.showwarning("Hapus komponen", f"Komponen {kode} masih dipakai {len(pakai)} analisa (mis. "
                                   f"{', '.join(pakai[:5])}). Hapus dulu dari analisa tersebut.", parent=self.app)
            return
        if messagebox.askyesno("Hapus komponen", f"Hapus komponen {kode} dari database?", parent=self.app):
            self.db["harga"] = [h for h in self.db["harga"] if h["kode"] != kode]
            self._simpan_db()
            self._isi_database()

    def _isi_daftar_analisa(self):
        tv = self.tv_a
        tv.delete(*tv.get_children())
        cari = self.v_cari_a.get().strip().lower()
        n = 0
        for a in self.db.get("analisa", []):
            if self.v_buatan_a.get() and not a.get("buatan"):
                continue
            if cari and cari not in a["nama"].lower() and not a["kode"].lower().startswith(cari):
                continue
            tv.insert("", "end", iid=a["kode"], values=(a["kode"], a["nama"], a["satuan"], a.get("divisi", ""),
                                                       len(a["komponen"]), rp(self.e.harga_satuan(a["kode"]))
                                                       if self.e else ""),
                      tags=("buatan",) if a.get("buatan") else ())
            n += 1
            if n >= 1500:
                break

    def _buka_analisa(self, salin=False):
        s = self.tv_a.selection()
        if s:
            JendelaAnalisa(self, s[0], salin=salin)

    def _hapus_analisa(self):
        s = self.tv_a.selection()
        if not s:
            return
        kode = s[0]
        dipakai = [b for b in (self.p or {}).get("rab", []) if b.get("kode") == kode]
        if not messagebox.askyesno("Hapus analisa", f"Hapus analisa {kode} dari database?" + (
                f"\n\nAnalisa ini dipakai {len(dipakai)} baris RAB di proyek yang dibuka (akan menjadi 'kode tidak "
                "ada')." if dipakai else ""), icon="warning", parent=self.app):
            return
        edb.hapus_analisa(self.db, kode)
        self._simpan_db()
        self._isi_daftar_analisa()

    def _set_db(self, db, pesan):
        self.db = db
        edb.simpan(self.folder, db)
        self.hitung()
        self._isi_setting()
        self._pilih_lapis(self.lapis, isi=False)
        self._segarkan_tab(paksa=True)
        messagebox.showinfo("Database AHSP", pesan, parent=self.app)

    def _impor_db(self):
        p = filedialog.askopenfilename(title="Pilih workbook database AHSP (Excel)",
                                       filetypes=[("Excel", "*.xlsx *.xlsm")])
        if not p:
            return
        if self.db.get("analisa") and not messagebox.askyesno(
                "Impor database", "Database AHSP yang sekarang akan DIGANTI seluruhnya (analisa & harga).\n\n"
                "Proyek yang ada tetap; angkanya dihitung ulang dengan database baru. Lanjut?", parent=self.app):
            return
        bawa_harga = bool(self.db.get("analisa")) and messagebox.askyesno(
            "Impor database", "Pertahankan harga yang sudah Anda isi (untuk komponen berkode sama yang di file baru "
            "belum berharga)?\n\nAnalisa & komponen buatan / ubahan Anda selalu dipertahankan.", parent=self.app)
        lama = self.db

        def selesai(db):
            n_a, n_h = edb.pertahankan_isian(lama, db, harga=bawa_harga)
            r = edb.ringkas(db)
            self._set_db(db, f"Database diimpor dari {os.path.basename(p)}:\n{r['analisa']} analisa, {r['harga']} "
                             f"komponen harga.\nDipertahankan: {n_a} analisa buatan/ubahan, {n_h} harga/komponen Anda.")
        self._jalan_latar(lambda: edb.baca_excel(p), selesai, "Membaca database AHSP…")

    def _impor_harga(self):
        if not self.db.get("analisa"):
            messagebox.showwarning("Impor harga", "Impor database AHSP dulu.", parent=self.app)
            return
        dae = self._daerah_lapis()
        if self.lapis == LAPIS_PROYEK:
            messagebox.showinfo("Impor harga", "Impor harga hanya ke harga dasar atau daftar harga daerah. Pilih salah "
                                "satu di 'Daftar harga' (tab Database → Harga).", parent=self.app)
            return
        p = filedialog.askopenfilename(title=f"Impor tabel HARGA (KODE, NAMA, HARGA) ke {self.nama_lapis()}",
                                       filetypes=[("Excel", "*.xlsx *.xlsm")])
        if not p:
            return

        def selesai(baru):
            if dae is not None:
                n = edb.gabung_harga_daerah(self.db, dae, baru)
                self._set_db(self.db, f"{n} harga daerah '{dae}' diisi dari {os.path.basename(p)}. Harga dasar & "
                                      "analisa tidak berubah. (Komponen yang belum ada di database dilewati.)")
                return
            n = edb.gabung_harga(self.db, baru)
            self._set_db(self.db, f"{n} harga diperbarui dari {os.path.basename(p)}. Analisa tidak berubah.")
        self._jalan_latar(lambda: edb.baca_excel(p), selesai, "Membaca harga…")

    def _ekspor_db(self):
        p = filedialog.asksaveasfilename(title="Simpan database AHSP ke Excel", defaultextension=".xlsx",
                                         initialfile="Database AHSP.xlsx", filetypes=[("Excel", "*.xlsx")])
        if p:
            self._jalan_latar(lambda: edb.tulis_excel(self.db, p),
                              lambda _: messagebox.showinfo("Ekspor", f"Tersimpan:\n{p}", parent=self.app),
                              "Menulis Excel…")

    def _template_db(self):
        p = filedialog.asksaveasfilename(title="Simpan template database AHSP", defaultextension=".xlsx",
                                         initialfile="Template Database AHSP.xlsx", filetypes=[("Excel", "*.xlsx")])
        if p:
            edb.buat_template(p)
            messagebox.showinfo("Template", f"Template tersimpan:\n{p}\n\nIsi tabel HARGA, ANALISA dan DETAIL, lalu "
                                "impor lewat 'Impor database AHSP (Excel)…'.", parent=self.app)

    def _jalan_latar(self, kerja, selesai, pesan):
        top = ui.Jendela(self.app)
        top.title("Mohon tunggu")
        top.transient(self.app)
        ttk.Label(top, text=pesan, padding=20).pack()
        pb = ctk.CTkProgressBar(top, mode="indeterminate", width=260)
        pb.pack(padx=20, pady=(0, 20))
        pb.start()
        hasil = {}

        def jalan():
            try:
                hasil["ok"] = kerja()
            except Exception as ex:  # noqa: BLE001
                hasil["galat"] = ex
            self.app.after(0, akhir)

        def akhir():
            pb.stop()
            top.destroy()
            if "galat" in hasil:
                messagebox.showerror("Gagal", str(hasil["galat"]), parent=self.app)
            else:
                selesai(hasil["ok"])
        threading.Thread(target=jalan, daemon=True).start()

    # ------------------------------------------------------------ ekspor
    def ekspor(self, pdf=False):
        if not self.e:
            return
        self.simpan_sekarang()
        awal = self.p.get("output") or ""
        folder = filedialog.askdirectory(title="Pilih folder untuk menyimpan hasil estimasi",
                                         initialdir=awal if os.path.isdir(awal) else None)
        if not folder:
            return
        self.p["output"] = folder
        nama = re.sub(r'[\\/:*?"<>|]+', " ", self.p.get("nama") or "Estimasi").strip()[:80]
        xlsx = os.path.join(folder, f"Estimasi {nama}.xlsx")
        pdfp = os.path.splitext(xlsx)[0] + ".pdf"
        import estimasi_excel as ex

        def kerja():
            ex.tulis(self.e, xlsx)
            if pdf:
                ex.ke_pdf(xlsx, pdfp)
            return pdfp if pdf else xlsx

        def selesai(hasil):
            self.p["riwayat"] = {"waktu": dt.datetime.now().strftime("%d/%m/%Y %H:%M"), "file": hasil}
            self.simpan_sekarang()
            self._label()
            if messagebox.askyesno("Ekspor", f"Tersimpan:\n{hasil}\n\nBuka file sekarang?", parent=self.app):
                try:
                    os.startfile(hasil)  # noqa: S606
                except AttributeError:
                    import subprocess
                    subprocess.Popen(["xdg-open", hasil])
        self._jalan_latar(kerja, selesai, "Membuat PDF…" if pdf else "Menulis Excel…")


# ------------------------------------------------------------------ editor database
class KomponenBaru(ui.Jendela):
    """Tambah komponen harga baru (upah / bahan / alat) ke database."""

    def __init__(self, h, callback=None, parent=None):
        super().__init__(parent or h.app)
        self.h, self.callback = h, callback
        self.title("Komponen harga baru")
        self.transient(parent or h.app)
        f = ttk.Frame(self, padding=14)
        f.pack(fill="both", expand=True)
        self.v = {k: tk.StringVar() for k in ("kategori", "nama", "satuan", "harga", "kode")}
        self.v["kategori"].set("Bahan")
        for i, (k, lab) in enumerate((("kategori", "Kategori"), ("nama", "Nama komponen"), ("satuan", "Satuan"),
                                      ("harga", "Harga (Rp)"), ("kode", "Kode (boleh dikosongkan)"))):
            ttk.Label(f, text=lab, width=22).grid(row=i, column=0, sticky="w", pady=3)
            if k == "kategori":
                w = ttk.Combobox(f, textvariable=self.v[k], values=["Upah", "Bahan", "Alat"], state="readonly",
                                 width=14)
            else:
                w = ttk.Entry(f, textvariable=self.v[k], width=40 if k == "nama" else 16)
            w.grid(row=i, column=1, sticky="w", pady=3)
        ttk.Label(f, text="Contoh: Bahan · Pipa PVC 3\" · batang · 125000", style="Kecil.TLabel").grid(
            row=5, column=0, columnspan=2, sticky="w", pady=(4, 8))
        ttk.Button(f, text="Simpan", style="Aksi.TButton", command=self.simpan).grid(row=6, column=1, sticky="e")
        self.after(200, self.grab_set)

    def simpan(self):
        db = self.h.db
        nama = " ".join(self.v["nama"].get().split())
        if not nama:
            messagebox.showwarning("Komponen", "Nama komponen belum diisi.", parent=self)
            return
        kat = self.v["kategori"].get() or "Bahan"
        kode = self.v["kode"].get().strip() or edb.kode_harga_baru(db, kat)
        if any(x["kode"] == kode for x in db["harga"]):
            messagebox.showwarning("Komponen", f"Kode {kode} sudah dipakai komponen lain.", parent=self)
            return
        db["harga"].append({"kode": kode, "kategori": kat, "nama": nama, "satuan": self.v["satuan"].get().strip(),
                            "harga": harga_id(self.v["harga"].get()) or 0.0, "dipakai": 0, "buatan": True})
        self.h._simpan_db()
        self.destroy()
        if self.callback:
            self.callback(kode)


class PilihHarga(ui.Jendela):
    """Pilih komponen dari daftar harga database (cari nama / kode)."""

    def __init__(self, h, callback, parent=None):
        super().__init__(parent or h.app)
        self.h, self.callback = h, callback
        self.title("Pilih komponen harga")
        self.transient(parent or h.app)
        self.geometry("820x520")
        f = ttk.Frame(self, padding=12)
        f.pack(fill="both", expand=True)
        bar = ttk.Frame(f)
        bar.pack(fill="x")
        ttk.Label(bar, text="Cari").pack(side="left")
        self.v_cari = tk.StringVar()
        e = ttk.Entry(bar, textvariable=self.v_cari, width=30)
        e.pack(side="left", padx=6)
        self.v_kat = tk.StringVar(value="Semua")
        cb = ttk.Combobox(bar, textvariable=self.v_kat, values=["Semua", "Upah", "Bahan", "Alat"], width=12,
                          state="readonly")
        cb.pack(side="left")
        cb.bind("<<ComboboxSelected>>", lambda e_: self.isi())
        self.v_cari.trace_add("write", lambda *_: self.after(200, self.isi))
        ttk.Button(bar, text="+ Komponen baru…",
                   command=lambda: KomponenBaru(self.h, self._pilih_kode, parent=self)).pack(side="right")
        bawah = ttk.Frame(f)
        bawah.pack(side="bottom", fill="x")
        ttk.Button(bawah, text="Pilih", style="Aksi.TButton", command=self.pilih).pack(side="right")
        bk, self.tv = tabel(f, [("kode", "KODE", 80, "w"), ("kat", "KATEGORI", 80, "center"),
                                ("nama", "NAMA", 400, "w"), ("sat", "SAT", 70, "center"), ("harga", "HARGA", 110, "e")],
                            tinggi=14)
        bk.pack(fill="both", expand=True, pady=8)
        self.tv.bind("<Double-1>", lambda e_: self.pilih())
        self.isi()
        e.focus_set()

    def isi(self):
        self.tv.delete(*self.tv.get_children())
        cari, kat, n = self.v_cari.get().strip().lower(), self.v_kat.get(), 0
        for x in self.h.db.get("harga", []):
            if kat != "Semua" and x["kategori"] != kat:
                continue
            if cari and cari not in x["nama"].lower() and cari not in x["kode"].lower():
                continue
            hg = self.h.e.harga_komp(x["kode"]) if self.h.e else float(x.get("harga") or 0)
            self.tv.insert("", "end", iid=x["kode"], values=(x["kode"], x["kategori"], x["nama"], x["satuan"],
                                                            rp(hg) if hg else ""))
            n += 1
            if n >= 1000:
                break

    def _pilih_kode(self, kode):
        self.destroy()
        self.callback(kode)

    def pilih(self):
        s = self.tv.selection()
        if s:
            self._pilih_kode(s[0])


class JendelaAnalisa(ui.Jendela):
    """Buat / ubah analisa harga satuan: kode, nama, satuan, divisi, kelompok, komponen & koefisien, harga komponen.
    Disimpan di database AHSP (ditandai buatan / ubahan, tetap ada walau database diimpor ulang)."""

    def __init__(self, h, kode=None, salin=False, uraian="", pakai=None):
        super().__init__(h.app)
        self.h, self.pakai = h, pakai
        db = h.db
        asli = next((a for a in db["analisa"] if a["kode"] == kode), None) if kode else None
        if asli is not None:
            self.a = json.loads(json.dumps(asli))
            self.kode_lama = None if salin else asli["kode"]
            if salin:
                k, i = f"{asli['kode']}-U", 2
                while any(x["kode"] == k for x in db["analisa"]):
                    k, i = f"{asli['kode']}-U{i}", i + 1
                self.a["kode"] = k
                self.a["nama"] = asli["nama"] + " (ubahan)"
        else:
            self.kode_lama = None
            self.a = {"kode": edb.kode_analisa_baru(db), "nama": uraian or "", "divisi": "PEKERJAAN LAIN-LAIN",
                      "kelompok": "Buatan sendiri", "satuan": "", "komponen": []}
        self.title(("Ubah analisa " + self.kode_lama) if self.kode_lama else "Analisa baru")
        self.transient(h.app)
        self.geometry("1060x640")
        f = ttk.Frame(self, padding=12)
        f.pack(fill="both", expand=True)
        g = ttk.Frame(f)
        g.pack(fill="x")
        self.v = {}
        for k, lab, w, r, c, span in (("kode", "Kode", 16, 0, 0, 1), ("satuan", "Satuan", 10, 0, 2, 1),
                                      ("nama", "Nama pekerjaan", 80, 1, 0, 3), ("divisi", "Divisi", 34, 2, 0, 1),
                                      ("kelompok", "Kelompok", 24, 2, 2, 1)):
            ttk.Label(g, text=lab).grid(row=r, column=c, sticky="w", padx=(0 if c == 0 else 12, 4), pady=2)
            self.v[k] = tk.StringVar(value=self.a.get(k, ""))
            ttk.Entry(g, textvariable=self.v[k], width=w).grid(row=r, column=c + 1, columnspan=span, sticky="w",
                                                                pady=2)
        bar = ttk.Frame(f)
        bar.pack(fill="x", pady=(8, 4))
        ttk.Button(bar, text="+ Dari daftar harga…", style="Aksi.TButton",
                   command=lambda: PilihHarga(self.h, self._tambah, parent=self)).pack(side="left")
        ttk.Button(bar, text="+ Komponen baru…",
                   command=lambda: KomponenBaru(self.h, self._tambah, parent=self)).pack(side="left", padx=6)
        ttk.Button(bar, text="Hapus komponen", command=self._hapus).pack(side="left")
        ttk.Button(bar, text="▲", width=3, command=lambda: self._geser(-1)).pack(side="left", padx=(6, 2))
        ttk.Button(bar, text="▼", width=3, command=lambda: self._geser(1)).pack(side="left")
        ttk.Label(bar, text=f"Klik dua kali KOEFISIEN atau HARGA untuk mengubah. Harga disimpan ke {h.nama_lapis()} "
                            "(ganti di tab Database).", style="Kecil.TLabel", wraplength=470).pack(side="left", padx=10)
        bawah = ttk.Frame(f)
        bawah.pack(side="bottom", fill="x", pady=(6, 0))
        self.lbl = ttk.Label(bawah, text="", style="Sub.TLabel", justify="left")
        self.lbl.pack(side="left")
        ttk.Button(bawah, text="Simpan", style="Aksi.TButton", command=self.simpan).pack(side="right")
        ttk.Button(bawah, text="Batal", command=self.destroy).pack(side="right", padx=6)
        bk, self.tv = tabel(f, [("kode", "KODE", 80, "w"), ("kat", "KATEGORI", 80, "center"),
                                ("nama", "KOMPONEN", 380, "w"), ("sat", "SAT", 60, "center"),
                                ("koef", "KOEFISIEN", 100, "e"), ("harga", "HARGA SAT.", 120, "e"),
                                ("jml", "JUMLAH", 120, "e")], tinggi=14)
        bk.pack(fill="both", expand=True)
        EditorSel(self.tv, ("koef", "harga"), self._ubah_sel)
        self.isi()

    def _harga(self, kh):
        if str(kh).startswith("→") and kh[1:] in self.h.e.A:
            return self.h.e.biaya_langsung(kh[1:])["jumlah"]
        return self.h.e.harga_komp(kh) if self.h.e else 0.0

    def isi(self):
        tv = self.tv
        sel = tv.selection()
        tv.delete(*tv.get_children())
        tot = {"Upah": 0.0, "Bahan": 0.0, "Alat": 0.0}
        for i, (kh, koef, kat, nama, sat) in enumerate(self.a["komponen"]):
            hg = self._harga(kh)
            jml = eh.rnd(koef * hg, 2)
            tot[kat if kat in tot else "Bahan"] += jml
            tv.insert("", "end", iid=str(i), values=(kh, kat, nama, sat, f"{koef:g}".replace(".", ","), rp(hg, 2),
                                                     rp(jml, 2)), tags=("merah",) if hg <= 0 else ())
        for s_ in sel:
            if tv.exists(s_):
                tv.selection_add(s_)
        st = self.h.e.s
        bl = sum(tot.values())
        b = max(float(st.get("bulat") or 1), 1)
        hs = eh.rnd(bl * (1 + float(st.get("oh") or 0)) / b, 0) * b
        self.lbl.configure(text=f"Upah {rp(tot['Upah'], 2)}  ·  Bahan {rp(tot['Bahan'], 2)}  ·  Alat "
                                f"{rp(tot['Alat'], 2)}  ·  Biaya langsung {rp(bl, 2)}  →  harga satuan "
                                f"(+ O&P {pct(st.get('oh') or 0, 0)}, dibulatkan) {rp(hs)}")

    def _tambah(self, kode):
        x = next((y for y in self.h.db["harga"] if y["kode"] == kode), None)
        if not x:
            return
        self.a["komponen"].append([kode, 1.0, x["kategori"], x["nama"], x["satuan"]])
        urut = {"Upah": 0, "Bahan": 1, "Alat": 2}
        self.a["komponen"].sort(key=lambda k: urut.get(k[2], 1))
        self.isi()
        i = next(j for j, k in enumerate(self.a["komponen"]) if k[0] == kode)
        self.tv.selection_set(str(i))
        self.tv.see(str(i))
        self.lift()

    def _hapus(self):
        for i in sorted((int(s_) for s_ in self.tv.selection()), reverse=True):
            del self.a["komponen"][i]
        self.isi()

    def _geser(self, arah):
        s_ = self.tv.selection()
        if not s_:
            return
        i = int(s_[0])
        j = i + arah
        if 0 <= j < len(self.a["komponen"]):
            k = self.a["komponen"]
            k[i], k[j] = k[j], k[i]
            self.isi()
            self.tv.selection_set(str(j))

    def _ubah_sel(self, iid, kol, teks):
        k = self.a["komponen"][int(iid)]
        v = harga_id(teks) if kol == "harga" else angka_id(teks)
        if kol == "koef":
            if v is None or v < 0:
                return
            k[1] = v
        elif kol == "harga" and not str(k[0]).startswith("→"):
            if any(y["kode"] == k[0] for y in self.h.db["harga"]):
                if self.h.lapis != LAPIS_DASAR and (v is None or v <= 0):
                    v = None
                self.h.set_harga(k[0], v)
        self.isi()

    def simpan(self):
        db = self.h.db
        a = self.a
        for k in ("kode", "nama", "satuan", "divisi", "kelompok"):
            a[k] = " ".join(self.v[k].get().split())
        if not a["kode"] or not a["nama"]:
            messagebox.showwarning("Analisa", "Kode dan nama pekerjaan wajib diisi.", parent=self)
            return
        if not a["satuan"]:
            messagebox.showwarning("Analisa", "Satuan pekerjaan belum diisi (mis. m2, m3, bh, ls).", parent=self)
            return
        if a["kode"] != self.kode_lama and any(x["kode"] == a["kode"] for x in db["analisa"]):
            messagebox.showwarning("Analisa", f"Kode {a['kode']} sudah dipakai analisa lain.", parent=self)
            return
        if not a["komponen"] and not messagebox.askyesno("Analisa", "Analisa belum punya komponen (harga 0). Tetap "
                                                         "simpan?", parent=self):
            return
        edb.simpan_analisa(db, a, self.kode_lama)
        lain = []
        if self.kode_lama and a["kode"] != self.kode_lama:  # kode diganti: rujukan & baris RAB semua proyek ikut
            edb.ganti_rujukan_analisa(db, self.kode_lama, a["kode"])
            edb.ganti_kode_rab(self.h.p, self.kode_lama, a["kode"])
            try:
                lain = self.h.gudang.ganti_kode(self.kode_lama, a["kode"], kecuali=self.h.pid)
            except OSError as ex:
                messagebox.showwarning("Analisa", f"Sebagian proyek lain gagal diperbarui:\n{ex}", parent=self)
        self.h._simpan_db()
        self.h.ubah()
        baru = self.kode_lama is None
        if lain:
            messagebox.showinfo("Analisa", f"Kode {self.kode_lama} → {a['kode']} juga diperbarui di {len(lain)} proyek "
                                "lain:\n" + "\n".join("• " + n for n in lain[:15]) +
                                (f"\n… dan {len(lain) - 15} lagi" if len(lain) > 15 else ""), parent=self)
        self.destroy()
        if baru and self.pakai:
            self.pakai(a["kode"])
        try:
            self.h._isi_database()
            self.h._cari()
        except Exception:  # noqa: BLE001
            pass
