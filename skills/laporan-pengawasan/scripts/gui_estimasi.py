#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Halaman "Estimasi RAB" di Civil AI Workspace (PySide6 / Qt6 bergaya iOS):
RAB berbasis AHSP, Rekap, RAP, Kebutuhan Bahan, Jadwal & Kurva S, Progres lapangan,
dan editor Database AHSP (harga dasar, per daerah, dan khusus proyek).
"""
import datetime as dt
import json
import os
import re
import shutil
import subprocess
import threading

from PySide6.QtCore import Qt, QTimer, Signal
from PySide6.QtGui import QColor, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QComboBox,
    QDialog,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QLineEdit,
    QProgressBar,
    QScrollArea,
    QSplitter,
    QStackedWidget,
    QTableWidget,
    QTableWidgetItem,
    QTreeWidget,
    QTreeWidgetItem,
    QVBoxLayout,
    QWidget,
)

import estimasi_db as edb
import estimasi_hitung as eh
import ui

KOLOM_RAB = (
    ("no", "NO", 46, "center"), ("uraian", "URAIAN PEKERJAAN", 310, "w"), ("kode", "KODE AHSP", 96, "w"),
    ("sat", "SAT", 56, "center"), ("vol", "VOLUME", 86, "e"), ("harga", "HARGA SATUAN", 112, "e"),
    ("jumlah", "JUMLAH (Rp)", 130, "e"), ("manual", "HARGA MANUAL", 108, "e"),
)
BISA_EDIT_RAB = {1: "uraian", 2: "kode", 3: "sat", 4: "vol", 7: "manual"}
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


def _bg_judul():
    return "#1E3A5F" if ui.apakah_gelap() else "#DDEBF7"


def _bg_total():
    return "#5C4813" if ui.apakah_gelap() else "#FFF2CC"


def _buat_tabel(kolom, pilih="single", baris_tinggi=30, stretch_kol=()):
    tv = QTableWidget()
    ui.atur_tabel(tv, kolom, stretch_kol=stretch_kol, pilih=pilih, baris_tinggi=baris_tinggi)
    return tv


def _set_sel(tv, row, col, teks="", anchor="w", editable=False, warna_fg=None, warna_bg=None, tebal=False):
    it = ui.item_tabel(teks, anchor, warna_fg=warna_fg, warna_bg=warna_bg, tebal=tebal)
    flags = it.flags()
    if editable:
        flags |= Qt.ItemFlag.ItemIsEditable
    else:
        flags &= ~Qt.ItemFlag.ItemIsEditable
    it.setFlags(flags)
    tv.setItem(row, col, it)
    return it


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
                hasil.append({
                    "id": pid, "nama": d.get("nama") or pid, "diubah": d.get("diubah", ""),
                    "n_baris": sum(1 for b in d.get("rab", []) if b.get("kode") or b.get("manual")),
                    "total": d.get("ringkas", {}).get("total"), "lokasi": d.get("setting", {}).get("lokasi", ""),
                })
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
        data = {"nama": nama, "dibuat": dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
                "setting": {"nama": nama}, "rab": [], "jadwal": {}, "progres": {}}
        data.update(isi or {})
        data["nama"] = nama
        self.tulis(pid, data)
        return pid

    def ganti_kode(self, lama, baru, kecuali=None):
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


# ------------------------------------------------------------------ halaman utama
class _DialogTunggu(QDialog):
    _sig_selesai = Signal(object, str)

    def __init__(self, parent, pesan, kerja, selesai):
        super().__init__(parent)
        self._selesai = selesai
        self.setWindowTitle("Mohon Tunggu")
        self.setModal(True)
        self.setFixedWidth(340)
        ui.pasang_ikon(self)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(20, 18, 20, 18)
        lay.setSpacing(12)
        lay.addWidget(QLabel(pesan))
        pb = QProgressBar()
        pb.setRange(0, 0)
        pb.setTextVisible(False)
        lay.addWidget(pb)
        self._sig_selesai.connect(self._on_done)

        def run():
            try:
                self._sig_selesai.emit(kerja(), "")
            except Exception as ex:  # noqa: BLE001
                self._sig_selesai.emit(None, str(ex))

        threading.Thread(target=run, daemon=True).start()

    def _on_done(self, ok, err):
        self.accept()
        if err:
            ui.galat(self.parent(), "Gagal", err)
        else:
            self._selesai(ok)


class HalamanEstimasi(QWidget):
    TAB = ("Dashboard", "Setting", "RAB", "Rekap", "RAP", "Kebutuhan", "Analisa", "Jadwal", "Progres", "Database")

    def __init__(self, app, induk, folder_data):
        super().__init__(induk)
        self.setObjectName("transparan")
        self.app = app
        self.folder = os.path.join(folder_data, "estimasi")
        self.gudang = Gudang(self.folder)
        self.db = edb.muat(self.folder)
        self.pid = None
        self.p = None
        self.e = None
        self._tab_aktif = None
        self._mengisi = False
        self._isi_set = False
        self.lapis = LAPIS_DASAR

        self._tmr_simpan = QTimer(self)
        self._tmr_simpan.setSingleShot(True)
        self._tmr_simpan.timeout.connect(self.simpan_sekarang)

        self._tmr_cari = QTimer(self)
        self._tmr_cari.setSingleShot(True)
        self._tmr_cari.timeout.connect(self._cari)

        self._tmr_h = QTimer(self)
        self._tmr_h.setSingleShot(True)
        self._tmr_h.timeout.connect(self._isi_database)

        self._tmr_a = QTimer(self)
        self._tmr_a.setSingleShot(True)
        self._tmr_a.timeout.connect(self._isi_daftar_analisa)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)

        self._hal_stack = QStackedWidget()
        lay.addWidget(self._hal_stack, 1)

        self.dash_proyek = ui.DashboardProyek(
            "Estimasi RAB",
            kartu_jenis=(),
            warna_aksen="UNGU",
            teks_baru="+ Buat Proyek",
            pakai_progres=False,
            on_kembali=lambda: self.app.tampil("dash"),
            on_buka=self.buka_ruang,
            on_baru=self.proyek_baru,
            on_rename=self._rename_dari_dash,
            on_hapus=self._hapus_dari_dash,
            on_duplikat=self._duplikat_dari_dash,
            ekstra=[("Impor Excel…", lambda: self._impor_excel(self.app))],
            teks_kosong="Belum ada proyek estimasi tersimpan. Klik '+ Buat Proyek' untuk memulai.",
        )
        self._hal_stack.addWidget(self.dash_proyek)

        wadah = QWidget()
        wadah.setObjectName("transparan")
        wl = QVBoxLayout(wadah)
        wl.setContentsMargins(24, 4, 24, 16)
        wl.setSpacing(10)
        wl.addWidget(self._bar())
        self.nb = ui.NotebookSegmen(padat=True)
        wl.addWidget(self.nb, 1)
        self._hal_stack.addWidget(wadah)

        self.f = {}
        for t in self.TAB:
            fr = QWidget()
            fr.setObjectName("transparan")
            self.nb.add(fr, t)
            self.f[t] = fr
        self.nb.berubah.connect(lambda _idx: self._segarkan_tab())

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
        self.ke_dashboard()

    # ------------------------------------------------------------ navigasi dashboard modul
    def ke_dashboard(self):
        self.simpan_sekarang()
        self._segarkan_dash()
        self._hal_stack.setCurrentIndex(0)
        if hasattr(self.app, "_perbarui_kepala"):
            self.app._perbarui_kepala()

    def _segarkan_dash(self):
        rows = []
        for x in self.gudang.daftar():
            p_raw = self.gudang.baca(x["id"]) or {}
            ada_prog = bool((p_raw.get("progres") or {}).get("periode"))
            n_it = x["n_baris"]
            if ada_prog:
                st = ("Final", "SUKSES_LEMBUT", "SUKSES")
                tahap = "Final"
            elif n_it:
                st = ("Berjalan", "AKSEN_LEMBUT", "AKSEN")
                tahap = "Draft"
            else:
                st = ("Baru", "KARTU_2", "REDUP")
                tahap = "Kosong"
            bag = [b for b in (x["lokasi"], rp(x["total"]) if x["total"] else "", f"{n_it} item", tahap) if b]
            rows.append({
                "id": x["id"],
                "nama": x["nama"],
                "ket": " · ".join(bag),
                "status": st,
                "progres": None,
            })
        self.dash_proyek.muat(rows, self.pid)

    def buka_ruang(self, pid=None):
        if pid and pid != self.pid:
            self.buka(pid)
        self._hal_stack.setCurrentIndex(1)
        if hasattr(self.app, "_perbarui_kepala"):
            self.app._perbarui_kepala()

    def buka_database(self):
        self.buka_ruang()
        self.nb.select(self.TAB.index("Database"))
        self._segarkan_tab()

    # ------------------------------------------------------------ bar proyek
    def _bar(self):
        k = ui.Kartu()
        b = QHBoxLayout(k)
        b.setContentsMargins(18, 12, 18, 12)
        b.setSpacing(10)
        b.addWidget(ui.buat_tombol("‹ Daftar Proyek", self.ke_dashboard))
        b.addWidget(ui.LencanaIkon("∑", "UNGU_LEMBUT", "UNGU", 36))

        info = QVBoxLayout()
        info.setContentsMargins(4, 0, 4, 0)
        info.setSpacing(2)
        atas = QHBoxLayout()
        tag = QLabel("PROYEK")
        tag.setObjectName("seksi")
        self.lbl_nama = QLabel("")
        self.lbl_nama.setStyleSheet("font-size: 15px; font-weight: 700;")
        atas.addWidget(tag)
        atas.addSpacing(8)
        atas.addWidget(self.lbl_nama, 1)
        self.lbl_info = QLabel("")
        self.lbl_info.setObjectName("sub")
        info.addLayout(atas)
        info.addWidget(self.lbl_info)
        b.addLayout(info, 1)

        b.addWidget(ui.buat_tombol("Ganti Nama", self.ganti_nama))
        b.addWidget(ui.buat_tombol("+ Baru", self.proyek_baru, gaya="lembut"))
        b.addWidget(ui.buat_tombol("Ekspor Excel…", lambda: self.ekspor(pdf=False), gaya="aksi"))
        b.addWidget(ui.buat_tombol("PDF", lambda: self.ekspor(pdf=True)))
        return k

    def _label(self):
        if not self.p:
            return
        self.lbl_nama.setText(self.p.get("nama", ""))
        e = self.e
        teks = f"{len(e.items)} item  ·  RAB {rp(e.total)}  ·  + PPN {rp(e.total_ppn)}" if e else ""
        self.lbl_info.setText(teks)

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
        self._tmr_simpan.stop()
        if self.pid and self.p is not None:
            if self.e:
                self.p["ringkas"] = {"total": self.e.total, "total_ppn": self.e.total_ppn}
            self.gudang.tulis(self.pid, self.p)

    def ubah(self, segarkan=True):
        self.hitung()
        if segarkan:
            self._segarkan_tab(paksa=True)
        self._tmr_simpan.start(700)

    def hitung(self):
        try:
            self.e = eh.Estimasi(self.db, self.p or {})
        except Exception as ex:  # noqa: BLE001
            self.e = None
            print("estimasi:", ex)
        self._label()

    def _tanya(self, judul, teks, awal=""):
        val, ok = QInputDialog.getText(self.app, judul, teks, text=awal)
        return " ".join(val.split()) if ok else ""

    def proyek_baru(self):
        nama = self._tanya("Proyek Baru", "Nama proyek estimasi:")
        if not nama:
            return
        isi = {}
        if self.p and ui.tanya_ya_tidak(
                self.app, "Proyek Baru",
                "Salin setting (pelaksana, PPN, O&P, parameter RAP, pengesahan) dari proyek yang sedang dibuka?"):
            st = json.loads(json.dumps(self.p.get("setting") or {}))
            for k in ("nama", "lokasi", "nodok", "tahun", "dana", "kota_tgl"):
                st.pop(k, None)
            isi["setting"] = st
        isi.setdefault("setting", {})["nama"] = nama
        self.buka(self.gudang.baru(nama, isi))
        self.nb.select(self.TAB.index("Setting"))
        self._segarkan_tab()
        self.buka_ruang()

    def ganti_nama(self, pid=None):
        pid = pid or self.pid
        d = self.p if pid == self.pid else self.gudang.baca(pid)
        nama = self._tanya("Ganti Nama Proyek", "Nama proyek estimasi:", d.get("nama", ""))
        if not nama:
            return False
        d["nama"] = nama
        self.gudang.tulis(pid, d)
        self._label()
        self._segarkan_dash()
        return True

    def _hapus_pid(self, pid, parent=None):
        if pid == self.pid and len(self.gudang.daftar()) <= 1:
            ui.peringatan(parent or self.app, "Hapus", "Minimal harus ada 1 proyek tersimpan.")
            return False
        nm = (self.gudang.baca(pid) or {}).get("nama", pid)
        if not ui.tanya_ya_tidak(
                parent or self.app, "Hapus Proyek",
                f"Hapus proyek estimasi '{nm}'?\n\nFile Excel/PDF hasil ekspor tidak disentuh.",
                peringatan_ikon=True):
            return False
        self.gudang.hapus(pid)
        if pid == self.pid:
            sisa = self.gudang.daftar()
            if sisa:
                self.buka(sisa[0]["id"])
        return True

    def _duplikat_pid(self, pid):
        src = self.gudang.baca(pid)
        if not src:
            return None
        nama = self._tanya("Duplikat Proyek", "Nama proyek baru:", (src.get("nama", "") + " (salinan)"))
        if not nama:
            return None
        isi_ = {k_: v for k_, v in src.items() if k_ in ("setting", "rab", "jadwal", "harga")}
        return self.gudang.baru(nama, json.loads(json.dumps(isi_)))

    def _impor_excel(self, parent=None):
        p, _ = QFileDialog.getOpenFileName(
            parent or self.app, "Impor isian proyek dari workbook estimasi (Excel)", "", "Excel (*.xlsx *.xlsm)")
        if not p:
            return None
        try:
            isi_ = edb.baca_proyek_excel(p)
        except Exception as ex:  # noqa: BLE001
            ui.galat(parent or self.app, "Impor", f"Gagal membaca file:\n{ex}")
            return None
        if not isi_["rab"]:
            ui.peringatan(parent or self.app, "Impor", "Tidak ditemukan sheet RAB berisi URAIAN PEKERJAAN / VOLUME.")
            return None
        nama = isi_["setting"].get("nama") or os.path.splitext(os.path.basename(p))[0]
        pid = self.gudang.baru(nama[:80], isi_)
        self.buka(pid)
        self.buka_ruang(pid)
        ui.info(self.app, "Impor", f"Proyek '{nama[:80]}' dibuat: {len(isi_['rab'])} baris RAB.")
        return pid

    def _rename_dari_dash(self, pid):
        if self.ganti_nama(pid):
            self._segarkan_dash()

    def _hapus_dari_dash(self, pid):
        if self._hapus_pid(pid, parent=self.app):
            self._segarkan_dash()

    def _duplikat_dari_dash(self, pid):
        if self._duplikat_pid(pid):
            self._segarkan_dash()

    def dialog_proyek(self):
        self.ke_dashboard()

    # ------------------------------------------------------------ tab umum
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
        lay = QVBoxLayout(f)
        lay.setContentsMargins(0, 0, 0, 0)
        sc = QScrollArea()
        sc.setWidgetResizable(True)
        sc.setFrameShape(QFrame.Shape.NoFrame)
        sc.viewport().setObjectName("transparan")
        self.dash_w = QWidget()
        self.dash_w.setObjectName("transparan")
        self.dash_lay = QVBoxLayout(self.dash_w)
        self.dash_lay.setContentsMargins(0, 0, 4, 12)
        self.dash_lay.setSpacing(12)
        sc.setWidget(self.dash_w)
        lay.addWidget(sc)

    def _kartu_angka(self, grid, judul, isi, row, col):
        k = ui.Kartu()
        kl = QVBoxLayout(k)
        kl.setContentsMargins(18, 14, 18, 14)
        kl.setSpacing(5)
        j = QLabel(judul)
        j.setStyleSheet("font-size: 13px; font-weight: 700;")
        kl.addWidget(j)
        kl.addWidget(ui.garis("h"))
        for lab, v, tebal in isi:
            b = QHBoxLayout()
            l1 = QLabel(lab)
            l1.setObjectName("sub")
            l2 = QLabel(v)
            if tebal:
                l2.setStyleSheet("font-weight: 700;")
            b.addWidget(l1)
            b.addStretch(1)
            b.addWidget(l2)
            kl.addLayout(b)
        kl.addStretch(1)
        grid.addWidget(k, row, col)
        return kl

    def _isi_dashboard(self):
        while self.dash_lay.count():
            it = self.dash_lay.takeAt(0)
            if it.widget():
                it.widget().deleteLater()
            elif it.layout():
                # hapus sublayout
                while it.layout().count():
                    sub = it.layout().takeAt(0)
                    if sub.widget():
                        sub.widget().deleteLater()
        e = self.e
        d = e.dashboard()

        atas = QGridLayout()
        atas.setSpacing(10)
        for i, (lab, v) in enumerate((
            ("NILAI RAB (EXCL. PPN)", rp(d["total"])), ("TOTAL + PPN", rp(d["total_ppn"])),
            ("JUMLAH ITEM", str(d["n_item"])), ("KELOMPOK PEKERJAAN", str(d["n_kelompok"])),
        )):
            k = ui.Kartu()
            kl = QVBoxLayout(k)
            kl.setContentsMargins(16, 12, 16, 12)
            kl.setSpacing(4)
            l1 = QLabel(lab)
            l1.setObjectName("seksi")
            l2 = QLabel(v)
            l2.setStyleSheet(f"font-size: 20px; font-weight: 700; color: {ui.warna('AKSEN')};")
            kl.addWidget(l1)
            kl.addWidget(l2)
            atas.addWidget(k, 0, i)
            atas.setColumnStretch(i, 1)
        self.dash_lay.addLayout(atas)

        g = QGridLayout()
        g.setSpacing(10)
        kt = d["komp_total"] or 1
        self._kartu_angka(g, "Komposisi Biaya Langsung", [
            ("Upah / Tenaga", f"{rp(d['komp']['Upah'])}  ({pct(d['komp']['Upah'] / kt, 1)})", False),
            ("Material / Bahan", f"{rp(d['komp']['Bahan'])}  ({pct(d['komp']['Bahan'] / kt, 1)})", False),
            ("Alat / Peralatan", f"{rp(d['komp']['Alat'])}  ({pct(d['komp']['Alat'] / kt, 1)})", False),
            ("Overhead & Profit + item manual", rp(d["total"] - d["komp_total"]), False),
            (f"PPN {pct(e.s['ppn'], 0)}", rp(d["ppn"]), False),
            ("Rata-rata biaya per item", rp(d["rata_item"]), False),
        ], 0, 0)
        self._kartu_angka(g, "Rencana Pelaksanaan (RAP)", [
            ("Total RAP (biaya pelaksanaan)", rp(d["total_rap"]), True),
            ("Laba kotor (RAB − RAP)", rp(d["laba"]), True),
            ("Margin laba", pct(d["margin"] or 0), True),
            (e.rap["status_teks"][:60], "", False),
        ], 0, 1)
        self._kartu_angka(g, "Kebutuhan Sumber Daya", [
            ("Nilai kebutuhan upah", rp(d["kebutuhan"]["Upah"]), False),
            ("Nilai kebutuhan bahan", rp(d["kebutuhan"]["Bahan"]), False),
            ("Nilai kebutuhan alat", rp(d["kebutuhan"]["Alat"]), False),
            ("Daftar harga dipakai", (e.daerah or "Harga dasar") + (
                f" + {len(self.p.get('harga'))} khusus proyek" if self.p.get("harga") else ""), False),
        ], 1, 0)
        self._kartu_angka(g, "Jadwal & Realisasi", [
            ("Lama pelaksanaan", d["periode"], False),
            ("Kumulatif rencana akhir", pct(d["rencana_akhir"]), False),
            (f"Realisasi kumulatif (periode {e.p_lapor or '-'})", pct(d["progres"]["realisasi"]), True),
            ("Deviasi vs rencana", pct(d["progres"]["deviasi"]), True),
            ("Nilai prestasi", rp(d["progres"]["prestasi"]), False),
        ], 1, 1)
        c = d["cek"]
        kl_cek = self._kartu_angka(g, "Pemeriksaan Otomatis", [
            ("Judul kelompok kembar", str(c["judul_kembar"]), False),
            ("Volume janggal (teks / negatif)", str(c["volume_janggal"]), False),
            ("Komponen dipakai tanpa harga", str(c["tanpa_harga"]), False),
            ("Kode AHSP tidak ada di database", str(c["kode_tidak_ada"]), False),
        ], 2, 0)
        bersih = d["cek_status"].startswith("BERSIH")
        kl_cek.addWidget(ui.Pil(d["cek_status"], "SUKSES_LEMBUT" if bersih else "PERINGATAN_LEMBUT",
                                "SUKSES" if bersih else "PERINGATAN"))

        kel = ui.Kartu()
        kell = QVBoxLayout(kel)
        kell.setContentsMargins(18, 14, 18, 14)
        kell.setSpacing(5)
        jk = QLabel("Biaya per Kelompok Pekerjaan")
        jk.setStyleSheet("font-size: 13px; font-weight: 700;")
        kell.addWidget(jk)
        kell.addWidget(ui.garis("h"))
        for x in e.kelompok:
            r = QHBoxLayout()
            l1 = QLabel(x["nama"][:46])
            l1.setObjectName("sub")
            l2 = QLabel(f"{rp(x['jumlah'])}   {pct(x['bobot'], 1)}")
            r.addWidget(l1)
            r.addStretch(1)
            r.addWidget(l2)
            kell.addLayout(r)
        if not e.kelompok:
            lm = QLabel("Belum ada kelompok (baris judul di RAB).")
            lm.setObjectName("sub")
            kell.addWidget(lm)
        kell.addStretch(1)
        g.addWidget(kel, 2, 1)
        g.setColumnStretch(0, 1)
        g.setColumnStretch(1, 1)
        self.dash_lay.addLayout(g)

        if not self.db.get("analisa"):
            w = QLabel("Database AHSP masih kosong — buka tab Database lalu impor database AHSP (sekali saja).")
            w.setStyleSheet(f"color: {ui.warna('PERINGATAN')}; font-weight: 700;")
            self.dash_lay.addWidget(w)
        self.dash_lay.addStretch(1)

    # ------------------------------------------------------------ SETTING
    FIELD = (("nama", "Nama proyek"), ("lokasi", "Lokasi / Kabupaten-Kota"), ("pemilik", "Pemilik / Owner"),
             ("pelaksana", "Konsultan / Kontraktor"), ("tahun", "Tahun anggaran"), ("nodok", "Nomor dokumen / kontrak"),
             ("dana", "Sumber dana"), ("jenis", "Jenis proyek"), ("kota_tgl", "Kota & tanggal dokumen"))
    PERSEN_F = (("ppn", "PPN (%)"), ("oh", "Overhead & Profit (%)"))
    RAP_F = (("fupah", "Faktor biaya upah (%)", "Upah borongan lapangan vs upah AHSP"),
             ("fbahan", "Faktor biaya bahan (%)", "Harga beli supplier vs harga satuan RAB"),
             ("falat", "Faktor biaya alat (%)", "Sewa alat lapangan vs harga AHSP"),
             ("flain", "Faktor subkon / lain (%)", "Jika ada item pekerjaan subkon"),
             ("ohp", "Overhead pelaksanaan (%)", "Biaya kantor proyek, staf, izin"),
             ("risk", "Cadangan risiko (%)", "Buffer cuaca, kenaikan harga, rework"),
             ("target", "Target margin minimum (%)", "Ambang status AMAN / WASPADA di RAP"))

    def _tab_setting(self, f):
        lay = QVBoxLayout(f)
        lay.setContentsMargins(0, 0, 0, 0)
        sc = QScrollArea()
        sc.setWidgetResizable(True)
        sc.setFrameShape(QFrame.Shape.NoFrame)
        sc.viewport().setObjectName("transparan")
        wadah = QWidget()
        wadah.setObjectName("transparan")
        gl = QGridLayout(wadah)
        gl.setContentsMargins(0, 0, 4, 12)
        gl.setSpacing(12)

        self.ed_set = {}
        gk = ui.Grup("Identitas Proyek")
        fk = QGridLayout()
        fk.setSpacing(6)
        for i, (k, lab) in enumerate(self.FIELD):
            fk.addWidget(QLabel(lab), i, 0)
            ed = QLineEdit()
            ed.textChanged.connect(self._setting_berubah)
            self.ed_set[k] = ed
            fk.addWidget(ed, i, 1)
        r = len(self.FIELD)
        fk.addWidget(QLabel("Logo kop (opsional)"), r, 0)
        bl_ = QHBoxLayout()
        ed_logo = QLineEdit()
        ed_logo.textChanged.connect(self._setting_berubah)
        self.ed_set["logo"] = ed_logo
        bl_.addWidget(ed_logo, 1)
        bl_.addWidget(ui.buat_tombol("Pilih…", self._pilih_logo))
        fk.addLayout(bl_, r, 1)
        fk.setColumnStretch(1, 1)
        gk.lay_isi.addLayout(fk)
        gk.lay_isi.addStretch(1)
        gl.addWidget(gk, 0, 0)

        gn = ui.Grup("Parameter Biaya, RAP & Jadwal")
        fn = QGridLayout()
        fn.setSpacing(6)
        for i, (k, lab) in enumerate(self.PERSEN_F):
            fn.addWidget(QLabel(lab), i, 0)
            ed = QLineEdit()
            ed.setFixedWidth(95)
            ed.textChanged.connect(self._setting_berubah)
            self.ed_set[k] = ed
            fn.addWidget(ed, i, 1)
        fn.addWidget(QLabel("Pembulatan harga satuan (Rp)"), 2, 0)
        ed_b = QLineEdit()
        ed_b.setFixedWidth(95)
        ed_b.textChanged.connect(self._setting_berubah)
        self.ed_set["bulat"] = ed_b
        fn.addWidget(ed_b, 2, 1)

        fn.addWidget(QLabel("Daerah harga"), 3, 0)
        self.cb_daerah = QComboBox()
        self.cb_daerah.addItems([TANPA_DAERAH])
        self.cb_daerah.currentTextChanged.connect(self._setting_berubah)
        fn.addWidget(self.cb_daerah, 3, 1, 1, 2)

        l_rap = QLabel("PARAMETER RAP")
        l_rap.setObjectName("seksi")
        fn.addWidget(l_rap, 4, 0, 1, 3)
        for i, (k, lab, ket) in enumerate(self.RAP_F, 5):
            fn.addWidget(QLabel(lab), i, 0)
            ed = QLineEdit()
            ed.setFixedWidth(95)
            ed.textChanged.connect(self._setting_berubah)
            self.ed_set["rap." + k] = ed
            fn.addWidget(ed, i, 1)
            lk = QLabel(ket)
            lk.setObjectName("kecil")
            fn.addWidget(lk, i, 2)

        rr = 5 + len(self.RAP_F)
        l_jd = QLabel("PARAMETER JADWAL")
        l_jd.setObjectName("seksi")
        fn.addWidget(l_jd, rr, 0, 1, 3)
        self.ed_set["jadwal.mulai"] = QLineEdit()
        self.ed_set["jadwal.mulai"].setFixedWidth(115)
        self.ed_set["jadwal.mulai"].textChanged.connect(self._setting_berubah)
        self.cb_jd_unit = QComboBox()
        self.cb_jd_unit.addItems(["Minggu", "Bulan"])
        self.cb_jd_unit.setFixedWidth(115)
        self.cb_jd_unit.currentTextChanged.connect(self._setting_berubah)
        self.ed_set["jadwal.periode"] = QLineEdit()
        self.ed_set["jadwal.periode"].setFixedWidth(95)
        self.ed_set["jadwal.periode"].textChanged.connect(self._setting_berubah)
        for j, (lb, w) in enumerate((
            ("Tanggal mulai (dd/mm/yyyy)", self.ed_set["jadwal.mulai"]),
            ("Satuan periode", self.cb_jd_unit),
            ("Jumlah periode", self.ed_set["jadwal.periode"]),
        ), rr + 1):
            fn.addWidget(QLabel(lb), j, 0)
            fn.addWidget(w, j, 1)
        fn.setColumnStretch(2, 1)
        gn.lay_isi.addLayout(fn)
        gl.addWidget(gn, 0, 1)

        gp = ui.Grup("Pengesahan / Tanda Tangan (RAB, REKAP, RAP, KEBUTUHAN, JADWAL, PROGRES)")
        fp = QGridLayout()
        fp.setSpacing(6)
        for c, t in enumerate(("Tampil", "Jabatan / peran", "Nama", "Instansi", "NIP (opsional)")):
            lh = QLabel(t)
            lh.setObjectName("kecil")
            fp.addWidget(lh, 0, c)
        self.ed_peng = []
        for i in range(6):
            cb = QCheckBox(f"Pihak {i + 1}")
            cb.toggled.connect(self._setting_berubah)
            fp.addWidget(cb, i + 1, 0)
            baris = {"tampil": cb}
            for c, k in enumerate(("jabatan", "nama", "instansi", "nip"), 1):
                ed = QLineEdit()
                ed.textChanged.connect(self._setting_berubah)
                fp.addWidget(ed, i + 1, c)
                baris[k] = ed
            self.ed_peng.append(baris)
        for c in (1, 2, 3, 4):
            fp.setColumnStretch(c, 1)
        gp.lay_isi.addLayout(fp)
        gl.addWidget(gp, 1, 0, 1, 2)
        gl.setColumnStretch(0, 1)
        gl.setColumnStretch(1, 1)

        sc.setWidget(wadah)
        lay.addWidget(sc)

    def _pilih_logo(self):
        p, _ = QFileDialog.getOpenFileName(self.app, "Pilih logo kop", "", "Gambar (*.png *.jpg *.jpeg *.bmp)")
        if p:
            self.ed_set["logo"].setText(os.path.normpath(p))

    def _isi_setting(self):
        self._isi_set = True
        s = eh.setting_lengkap(self.p.get("setting"))
        for k, _ in self.FIELD:
            self.ed_set[k].setText(str(s.get(k) or ""))
        self.ed_set["logo"].setText(s.get("logo") or "")
        for k, _ in self.PERSEN_F:
            self.ed_set[k].setText(f"{float(s.get(k) or 0) * 100:g}".replace(".", ","))
        self.ed_set["bulat"].setText(f"{float(s.get('bulat') or 1):g}")

        self.cb_daerah.blockSignals(True)
        self.cb_daerah.clear()
        self.cb_daerah.addItems([TANPA_DAERAH] + edb.daftar_daerah(self.db))
        dae_val = s.get("daerah") if s.get("daerah") in (self.db.get("daerah") or {}) else TANPA_DAERAH
        self.cb_daerah.setCurrentText(dae_val)
        self.cb_daerah.blockSignals(False)

        for k, _, _ in self.RAP_F:
            self.ed_set["rap." + k].setText(f"{float(s['rap'].get(k) or 0) * 100:g}".replace(".", ","))
        tg = eh.tanggal(s["jadwal"].get("mulai"))
        self.ed_set["jadwal.mulai"].setText(tg.strftime("%d/%m/%Y") if tg else "")
        self.cb_jd_unit.setCurrentText(s["jadwal"].get("unit") or "Minggu")
        self.ed_set["jadwal.periode"].setText(str(s["jadwal"].get("periode") or 12))
        for b, ps in zip(self.ed_peng, s["pengesahan"]):
            b["tampil"].setChecked(bool(ps.get("tampil")))
            for k in ("jabatan", "nama", "instansi", "nip"):
                b[k].setText(ps.get(k) or "")
        self._isi_set = False

    def _setting_berubah(self):
        if self._isi_set or not self.p:
            return
        s = self.p.setdefault("setting", {})
        for k, _ in self.FIELD:
            s[k] = self.ed_set[k].text().strip()
        s["logo"] = self.ed_set["logo"].text().strip()
        for k, _ in self.PERSEN_F:
            v = angka_id(self.ed_set[k].text())
            if v is not None:
                s[k] = v / 100
        v = harga_id(self.ed_set["bulat"].text())
        if v is not None and v > 0:
            s["bulat"] = v
        dae = self.cb_daerah.currentText()
        dae = "" if dae == TANPA_DAERAH else dae
        ganti_daerah = dae != (s.get("daerah") or "")
        s["daerah"] = dae
        rap = s.setdefault("rap", {})
        for k, _, _ in self.RAP_F:
            v = angka_id(self.ed_set["rap." + k].text())
            if v is not None:
                rap[k] = v / 100
        jd = s.setdefault("jadwal", {})
        tg = eh.tanggal(self.ed_set["jadwal.mulai"].text())
        jd["mulai"] = tg.strftime("%Y-%m-%d") if tg else ""
        jd["unit"] = self.cb_jd_unit.currentText() or "Minggu"
        v = angka_id(self.ed_set["jadwal.periode"].text())
        if v and v >= 1:
            jd["periode"] = int(min(v, eh.MAKS_PERIODE))
        s["pengesahan"] = [{
            "tampil": b["tampil"].isChecked(),
            **{k: b[k].text().strip() for k in ("jabatan", "nama", "instansi", "nip")},
        } for b in self.ed_peng]
        self.ubah(segarkan=False)
        if ganti_daerah:
            self._lapis_awal()

    # ------------------------------------------------------------ RAB
    def _tab_rab(self, f):
        lay = QHBoxLayout(f)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(12)

        sp = QSplitter(Qt.Orientation.Horizontal)
        lay.addWidget(sp)

        kiri = QWidget()
        kiri.setObjectName("transparan")
        kl = QVBoxLayout(kiri)
        kl.setContentsMargins(0, 0, 4, 0)
        kl.setSpacing(8)

        bar = QHBoxLayout()
        bar.setSpacing(6)
        for teks, cmd in (
            ("+ Judul", lambda: self._tambah_rab(judul=True)),
            ("+ Item", lambda: self._tambah_rab()),
            ("+ Item ls", self._tambah_ls),
            ("Sisip Atas", lambda: self._tambah_rab(sisip=True)),
            ("Hapus", self._hapus_rab),
            ("▲", lambda: self._geser_rab(-1)),
            ("▼", lambda: self._geser_rab(1)),
        ):
            bar.addWidget(ui.buat_tombol(teks, cmd, gaya="bahaya" if teks == "Hapus" else "biasa"))
        bar.addStretch(1)
        kl.addLayout(bar)

        hint = QLabel("Klik 2× sel untuk edit (Uraian, Kode, Satuan, Volume, Harga manual). Pekerjaan tanpa analisa: '+ Item ls' / isi Harga manual, atau buat 'Analisa Baru'.")
        hint.setObjectName("kecil")
        hint.setWordWrap(True)
        kl.addWidget(hint)

        self.tv_rab = _buat_tabel(KOLOM_RAB, pilih="extended", baris_tinggi=28)
        self.tv_rab.setEditTriggers(QAbstractItemView.EditTrigger.DoubleClicked | QAbstractItemView.EditTrigger.EditKeyPressed)
        self.tv_rab.itemChanged.connect(self._on_edit_rab)
        QShortcut(QKeySequence(Qt.Key.Key_Delete), self.tv_rab, activated=self._hapus_rab)
        kl.addWidget(self.tv_rab, 1)

        self.lbl_rab = QLabel("")
        self.lbl_rab.setStyleSheet("font-weight: 700;")
        self.lbl_rab.setAlignment(Qt.AlignmentFlag.AlignRight)
        kl.addWidget(self.lbl_rab)

        kanan = ui.Kartu()
        kanan.setMinimumWidth(360)
        kn = QVBoxLayout(kanan)
        kn.setContentsMargins(16, 14, 16, 14)
        kn.setSpacing(8)
        j_cari = QLabel("Cari Analisa AHSP")
        j_cari.setStyleSheet("font-size: 14px; font-weight: 700;")
        kn.addWidget(j_cari)

        g = QGridLayout()
        self.e_k1, self.e_k2 = QLineEdit(), QLineEdit()
        self.e_k1.setPlaceholderText("Kata kunci 1 (mis. beton)")
        self.e_k2.setPlaceholderText("Kata kunci 2 (mis. kolom)")
        for ed in (self.e_k1, self.e_k2):
            ed.textChanged.connect(lambda *_: self._tmr_cari.start(250))
        g.addWidget(QLabel("Kata kunci 1"), 0, 0)
        g.addWidget(self.e_k1, 0, 1)
        g.addWidget(QLabel("Kata kunci 2"), 1, 0)
        g.addWidget(self.e_k2, 1, 1)
        kn.addLayout(g)

        self.lbl_cari = QLabel("Ketik kata kunci, mis. beton + kolom.")
        self.lbl_cari.setObjectName("kecil")
        kn.addWidget(self.lbl_cari)

        self.tv_cari = _buat_tabel([("kode", "KODE", 72, "w"), ("nama", "NAMA ANALISA", 170, "w"),
                                    ("sat", "SAT", 42, "center"), ("harga", "HARGA", 80, "e")],
                                   baris_tinggi=26, stretch_kol=("nama",))
        self.tv_cari.currentCellChanged.connect(lambda *_: self._detail_cari())
        self.tv_cari.cellDoubleClicked.connect(lambda *_: self._pakai_analisa(baru=False))
        kn.addWidget(self.tv_cari, 1)

        b2 = QHBoxLayout()
        b2.addWidget(ui.buat_tombol("Pakai ke Terpilih", lambda: self._pakai_analisa(baru=False)))
        b2.addWidget(ui.buat_tombol("+ Item Baru", lambda: self._pakai_analisa(baru=True), gaya="aksi"))
        kn.addLayout(b2)

        b3 = QHBoxLayout()
        b3.addWidget(ui.buat_tombol("Analisa Baru…", self._analisa_baru_rab, gaya="lembut"))
        b3.addWidget(ui.buat_tombol("Edit…", self._edit_analisa_rab))
        b3.addWidget(ui.buat_tombol("Duplikat…", lambda: self._edit_dari_cari(salin=True)))
        kn.addLayout(b3)

        self.lbl_det = QLabel("")
        self.lbl_det.setObjectName("kecil")
        self.lbl_det.setWordWrap(True)
        kn.addWidget(self.lbl_det)

        sp.addWidget(kiri)
        sp.addWidget(kanan)
        sp.setStretchFactor(0, 3)
        sp.setStretchFactor(1, 2)
        self._cari_kodes = []

    def _isi_rab(self):
        tv, e = self.tv_rab, self.e
        sel = self._sel_rab()
        self._mengisi = True
        tv.blockSignals(True)
        tv.setRowCount(len(e.baris))
        for row, x in enumerate(e.baris):
            b = self.p["rab"][x["i"]]
            man = b.get("manual")
            if x["judul_baris"]:
                vals = ("", x["uraian"], "", "", "", "",
                        rp(sum(y["jumlah"] or 0 for y in e.items if y["judul"] == x["uraian"]), 2), "")
                bg, fg, tbl = _bg_judul(), None, True
            elif x["item"]:
                vals = (x["no"], x["uraian"], x["kode"], x["satuan"],
                        rp(x["vol"], 2) if x["vol"] is not None else str(b.get("volume") or ""),
                        rp(x["harga"]), rp(x["jumlah"], 2) if x["jumlah"] is not None else "",
                        rp(man) if man not in (None, "") else "")
                bg = None
                fg = ui.warna("BAHAYA") if (x["janggal"] or x["satuan"] == "?") else None
                tbl = False
            else:
                vals = ("", x["uraian"], "", "", "", "", "", "")
                bg, fg, tbl = None, ui.warna("REDUP"), False
            for col, ((_, _, _, anc), val) in enumerate(zip(KOLOM_RAB, vals)):
                _set_sel(tv, row, col, val, anc, editable=(col in BISA_EDIT_RAB),
                         warna_fg=fg, warna_bg=bg, tebal=tbl)
        tv.blockSignals(False)
        self._mengisi = False
        for r in sel:
            if r < tv.rowCount():
                tv.selectRow(r)
        self.lbl_rab.setText(f"JUMLAH  {rp(e.total, 2)}     PPN {pct(e.s['ppn'], 0)}  {rp(e.ppn)}     "
                             f"TOTAL  {rp(e.total_ppn)}")

    def _on_edit_rab(self, item):
        if self._mengisi:
            return
        col = item.column()
        if col not in BISA_EDIT_RAB:
            return
        i = item.row()
        kol = BISA_EDIT_RAB[col]
        teks = item.text().strip()
        b = self.p["rab"][i]
        if kol == "uraian":
            b["uraian"] = teks
            if getattr(self, "_ls_berikut", None) == i:
                self._ls_berikut = None
                QTimer.singleShot(50, lambda r=i: self._mulai_edit_rab(r, 7))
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

    def _mulai_edit_rab(self, row, col):
        if 0 <= row < self.tv_rab.rowCount():
            self.tv_rab.setCurrentCell(row, col)
            it = self.tv_rab.item(row, col)
            if it:
                self.tv_rab.editItem(it)

    def _tambah_ls(self):
        pos = self._tambah_rab(isi={"uraian": "", "kode": "", "satuan": "ls", "volume": 1, "manual": 0})
        self._ls_berikut = pos
        QTimer.singleShot(50, lambda: self._mulai_edit_rab(pos, 1))

    def _analisa_baru_rab(self):
        sel = self._sel_rab()
        b = self.p["rab"][sel[0]] if sel else None
        uraian = b.get("uraian", "") if b and not (b.get("kode") in self.e.A) else ""
        JendelaAnalisa(self, None, uraian=uraian, pakai=self._pakai_kode_ke_baris).exec()

    def _edit_analisa_rab(self):
        r = self.tv_cari.currentRow()
        kode = self._cari_kodes[r] if 0 <= r < len(self._cari_kodes) else None
        if not kode:
            sel = self._sel_rab()
            kode = self.p["rab"][sel[0]].get("kode") if sel else None
            kode = kode if kode in self.e.A else None
        if not kode:
            ui.info(self.app, "Edit Analisa", "Pilih baris RAB yang berkode AHSP (atau hasil pencarian) dulu.")
            return
        JendelaAnalisa(self, kode).exec()

    def _edit_dari_cari(self, salin):
        r = self.tv_cari.currentRow()
        if 0 <= r < len(self._cari_kodes):
            kode = self._cari_kodes[r]
            JendelaAnalisa(self, kode, salin=salin, pakai=self._pakai_kode_ke_baris if salin else None).exec()

    def _pakai_kode_ke_baris(self, kode):
        sel = self._sel_rab()
        a = self.e.A.get(kode, {})
        if sel and not self.p["rab"][sel[0]].get("kode") and self.p["rab"][sel[0]].get("manual") in (None, ""):
            b = self.p["rab"][sel[0]]
            b["kode"] = kode
            b["uraian"] = b.get("uraian") or a.get("nama", "")
            self.ubah()
            self.tv_rab.selectRow(sel[0])
        else:
            self._tambah_rab(isi={"uraian": a.get("nama", ""), "kode": kode, "volume": None, "manual": None})

    def _sel_rab(self):
        return sorted({it.row() for it in self.tv_rab.selectedItems()})

    def _tambah_rab(self, judul=False, sisip=False, isi=None):
        sel = self._sel_rab()
        baris = isi or {"uraian": "KELOMPOK PEKERJAAN BARU" if judul else "", "kode": "", "volume": None, "manual": None}
        pos = (sel[0] if sisip else sel[-1] + 1) if sel else len(self.p["rab"])
        self.p["rab"].insert(pos, baris)
        self.ubah()
        self.tv_rab.selectRow(pos)
        if not isi:
            QTimer.singleShot(50, lambda: self._mulai_edit_rab(pos, 1))
        return pos

    def _hapus_rab(self):
        sel = self._sel_rab()
        if not sel:
            return
        if len(sel) > 1 and not ui.tanya_ya_tidak(self.app, "Hapus", f"Hapus {len(sel)} baris RAB?"):
            return
        for i in reversed(sel):
            del self.p["rab"][i]
        self.ubah()
        if self.p["rab"]:
            self.tv_rab.selectRow(min(sel[0], len(self.p["rab"]) - 1))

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
        self.tv_rab.clearSelection()
        for k in range(len(blok)):
            self.tv_rab.selectRow(pos + k)

    def _cari(self):
        tv = self.tv_cari
        tv.setRowCount(0)
        self._cari_kodes = []
        if not self.e:
            return
        hasil = self.e.cari(self.e_k1.text(), self.e_k2.text(), batas=400)
        tv.setRowCount(len(hasil))
        for r, a in enumerate(hasil):
            self._cari_kodes.append(a["kode"])
            tv.setItem(r, 0, ui.item_tabel(a["kode"], "w"))
            tv.setItem(r, 1, ui.item_tabel(a["nama"], "w"))
            tv.setItem(r, 2, ui.item_tabel(a["satuan"], "center"))
            tv.setItem(r, 3, ui.item_tabel(rp(self.e.harga_satuan(a["kode"])), "e"))
        self.lbl_cari.setText(
            (f"{len(hasil)} hasil" + (" (dibatasi 400)" if len(hasil) >= 400 else ""))
            if (self.e_k1.text().strip() or self.e_k2.text().strip())
            else "Ketik kata kunci, mis. beton + kolom."
        )

    def _detail_cari(self):
        r = self.tv_cari.currentRow()
        if not (self.e and 0 <= r < len(self._cari_kodes)):
            return
        kode = self._cari_kodes[r]
        a = self.e.A.get(kode)
        bl = self.e.biaya_langsung(kode)
        teks = [f"{a['kode']} — {a['nama']}  (/{a['satuan']})", f"Divisi: {a.get('divisi', '')}"]
        for _kh, nama, kat, sat, koef, harga, jml in bl["rinci"][:10]:
            teks.append(f"  [{kat[:1]}] {nama[:34]} · {koef:g} {sat} × {rp(harga)} = {rp(jml)}")
        if len(bl["rinci"]) > 10:
            teks.append(f"  … {len(bl['rinci']) - 10} komponen lain")
        teks.append(f"Biaya langsung {rp(bl['jumlah'], 2)}  →  harga satuan {rp(self.e.harga_satuan(kode))}")
        self.lbl_det.setText("\n".join(teks))

    def _pakai_analisa(self, baru):
        r = self.tv_cari.currentRow()
        if not (0 <= r < len(self._cari_kodes)):
            return
        kode = self._cari_kodes[r]
        sel = self._sel_rab()
        if not baru and sel:
            b = self.p["rab"][sel[0]]
            b["kode"] = kode
            if not b.get("uraian") or b.get("uraian") == "KELOMPOK PEKERJAAN BARU":
                b["uraian"] = self.e.A[kode]["nama"]
            b["manual"] = None
            self.ubah()
            self.tv_rab.selectRow(sel[0])
            QTimer.singleShot(50, lambda: self._mulai_edit_rab(sel[0], 4))
        else:
            pos = self._tambah_rab(isi={"uraian": self.e.A[kode]["nama"], "kode": kode, "volume": None, "manual": None})
            QTimer.singleShot(50, lambda: self._mulai_edit_rab(pos, 4))

    # ------------------------------------------------------------ REKAP
    def _tab_rekap(self, f):
        lay = QVBoxLayout(f)
        lay.setContentsMargins(0, 0, 0, 0)
        self.tv_rekap = _buat_tabel([
            ("no", "NO", 50, "center"), ("nama", "URAIAN PEKERJAAN (per kelompok)", 500, "w"),
            ("jumlah", "JUMLAH (Rp)", 180, "e"), ("bobot", "BOBOT (%)", 110, "e"),
        ], stretch_kol=("nama",))
        lay.addWidget(self.tv_rekap)

    def _isi_rekap(self):
        tv, e = self.tv_rekap, self.e
        tv.setRowCount(0)
        baris = []
        for i, k in enumerate(e.kelompok, 1):
            baris.append(((str(i), k["nama"], rp(k["jumlah"], 2), pct(k["bobot"])), None, False))
        baris += [
            (("", "JUMLAH", rp(e.total, 2), pct(1 if e.total else 0)), _bg_total(), True),
            (("", f"PPN {pct(e.s['ppn'], 0)}", rp(e.ppn), ""), None, False),
            (("", "TOTAL", rp(e.total_ppn), ""), _bg_total(), True),
            (("", "", "", ""), None, False),
            (("", "KOMPOSISI BIAYA LANGSUNG", "", ""), _bg_judul(), True),
        ]
        kt = e.komp_total or 1
        for lab, k in (("Upah / Tenaga", "Upah"), ("Material / Bahan", "Bahan"), ("Alat / Peralatan", "Alat")):
            baris.append((("", lab, rp(e.komp[k], 2), pct(e.komp[k] / kt)), None, False))
        baris += [
            (("", "TOTAL BIAYA LANGSUNG", rp(e.komp_total, 2), ""), _bg_total(), True),
            (("", "Overhead & Profit + item tanpa rincian AHSP", rp(e.total - e.komp_total, 2), ""), None, False),
        ]
        tv.setRowCount(len(baris))
        for r, (vals, bg, tbl) in enumerate(baris):
            for c, (val, anc) in enumerate(zip(vals, ("center", "w", "e", "e"))):
                tv.setItem(r, c, ui.item_tabel(val, anc, warna_bg=bg, tebal=tbl))

    # ------------------------------------------------------------ RAP
    def _tab_rap(self, f):
        lay = QVBoxLayout(f)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(8)
        self._kol_rap = [
            ("no", "NO", 42, "center"), ("uraian", "URAIAN", 250, "w"), ("sat", "SAT", 48, "center"),
            ("vol", "VOLUME", 76, "e"), ("rab", "JUMLAH RAB", 120, "e"), ("u", "UPAH", 110, "e"),
            ("b", "BAHAN", 110, "e"), ("a", "ALAT", 90, "e"), ("l", "LAIN/SUBKON", 96, "e"),
            ("rap", "JUMLAH RAP", 120, "e"), ("laba", "LABA", 110, "e"), ("margin", "MARGIN", 72, "e"),
        ]
        self.tv_rap = _buat_tabel(self._kol_rap)
        lay.addWidget(self.tv_rap, 1)
        self.lbl_rap = QLabel("")
        self.lbl_rap.setObjectName("sub")
        self.lbl_rap.setWordWrap(True)
        lay.addWidget(self.lbl_rap)

    def _isi_rap(self):
        tv, e = self.tv_rap, self.e
        tgt = e.s["rap"]["target"]
        baris = []
        for x in e.baris:
            if x["judul_baris"]:
                g = [y for y in e.items if y["judul"] == x["uraian"]]
                s = {k: sum(y[k] for y in g) for k in ("rab", "rap_u", "rap_b", "rap_a", "rap_l", "rap", "laba")}
                baris.append((("", x["uraian"], "", "", rp(s["rab"]), rp(s["rap_u"]), rp(s["rap_b"]),
                               rp(s["rap_a"]), rp(s["rap_l"]), rp(s["rap"]), rp(s["laba"]),
                               pct(s["laba"] / s["rab"], 1) if s["rab"] else ""), None, _bg_judul(), True))
            elif x["item"]:
                buruk = x["laba"] < 0 or (x["margin"] is not None and x["margin"] < tgt)
                baris.append(((x["no"], x["uraian"], x["satuan"], rp(x["vol"], 2), rp(x["rab"]),
                               rp(x["rap_u"]), rp(x["rap_b"]), rp(x["rap_a"]), rp(x["rap_l"]),
                               rp(x["rap"]), rp(x["laba"]), pct(x["margin"], 1) if x["margin"] is not None else ""),
                              ui.warna("BAHAYA") if buruk else None, None, False))
        t, r = e.rap, e.s["rap"]
        baris.append((("", "JUMLAH BIAYA LANGSUNG", "", "", rp(t["rab"]), rp(t["rap_u"]), rp(t["rap_b"]),
                       rp(t["rap_a"]), rp(t["rap_l"]), rp(t["rap"]), rp(t["laba_langsung"]),
                       pct(t["laba_langsung"] / t["rab"], 1) if t["rab"] else ""), None, _bg_total(), True))
        tv.setRowCount(len(baris))
        for row, (vals, fg, bg, tbl) in enumerate(baris):
            for col, ((_, _, _, anc), val) in enumerate(zip(self._kol_rap, vals)):
                tv.setItem(row, col, ui.item_tabel(val, anc, warna_fg=fg, warna_bg=bg, tebal=tbl))
        self.lbl_rap.setText(
            f"Overhead pelaksanaan {pct(r['ohp'], 0)}: {rp(t['overhead'])}   ·   Cadangan risiko {pct(r['risk'], 0)}: "
            f"{rp(t['risiko'])}   ·   TOTAL RAP: {rp(t['total_rap'], 2)}\n"
            f"Nilai RAB: {rp(t['nilai_rab'], 2)}   ·   LABA KOTOR: {rp(t['laba'], 2)}   ·   MARGIN: "
            f"{pct(t['margin'] or 0)}   →   {t['status_teks']}\n"
            f"Sumber laba: O&P {rp(t['ohp'])} + efisiensi {rp(t['efisiensi'])} − overhead {rp(t['overhead'])} − "
            f"risiko {rp(t['risiko'])} = {rp(t['rekon'])}"
        )

    # ------------------------------------------------------------ KEBUTUHAN
    def _tab_kebutuhan(self, f):
        lay = QVBoxLayout(f)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(8)
        bar = QHBoxLayout()
        bar.addWidget(QLabel("Tampilkan"))
        self.cb_keb = QComboBox()
        self.cb_keb.addItems(["Semua", "Upah", "Bahan", "Alat"])
        self.cb_keb.currentTextChanged.connect(lambda *_: self._isi_kebutuhan())
        bar.addWidget(self.cb_keb)
        lk = QLabel("Volume = kebutuhan KOTOR sesuai koefisien AHSP (belum termasuk susut).")
        lk.setObjectName("kecil")
        bar.addWidget(lk, 1)
        lay.addLayout(bar)
        self._kol_keb = [
            ("no", "NO", 44, "center"), ("kode", "KODE", 85, "w"), ("nama", "NAMA KOMPONEN", 350, "w"),
            ("kat", "KATEGORI", 80, "center"), ("sat", "SAT", 60, "center"), ("keb", "KEBUTUHAN", 120, "e"),
            ("harga", "HARGA SAT.", 110, "e"), ("jml", "JUMLAH (Rp)", 140, "e"),
        ]
        self.tv_keb = _buat_tabel(self._kol_keb, stretch_kol=("nama",))
        lay.addWidget(self.tv_keb, 1)
        self.lbl_keb = QLabel("")
        self.lbl_keb.setObjectName("sub")
        lay.addWidget(self.lbl_keb)

    def _isi_kebutuhan(self):
        tv, e = self.tv_keb, self.e
        flt = self.cb_keb.currentText()
        baris = [z for z in e.kebutuhan if flt == "Semua" or z["kategori"] == flt]
        tv.setRowCount(len(baris))
        for r, z in enumerate(baris):
            fg = ui.warna("BAHAYA") if z["harga"] <= 0 else None
            vals = (r + 1, z["kode"], z["nama"], z["kategori"], z["satuan"], rp(z["kebutuhan"], 4),
                    rp(z["harga"]), rp(z["jumlah"], 2))
            for c, ((_, _, _, anc), val) in enumerate(zip(self._kol_keb, vals)):
                tv.setItem(r, c, ui.item_tabel(val, anc, warna_fg=fg))
        kt = e.kebutuhan_total
        tot = sum(kt.values())
        cocok = "COCOK dengan biaya langsung REKAP" if abs(tot - e.komp_total) < 1 else \
            f"BEDA dengan biaya langsung REKAP ({rp(e.komp_total, 2)})"
        self.lbl_keb.setText(f"Upah {rp(kt['Upah'], 2)}   ·   Bahan {rp(kt['Bahan'], 2)}   ·   Alat {rp(kt['Alat'], 2)}"
                             f"   ·   TOTAL {rp(tot, 2)} — {cocok}")

    # ------------------------------------------------------------ ANALISA
    def _tab_analisa(self, f):
        lay = QVBoxLayout(f)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(8)
        lk = QLabel("Rincian analisa AHSP yang dipakai di RAB (klik ▸ untuk membuka komponen).")
        lk.setObjectName("kecil")
        lay.addWidget(lk)
        self.tv_ana = QTreeWidget()
        self.tv_ana.setHeaderLabels(["KODE", "URAIAN ANALISA / KOMPONEN", "SAT", "KOEFISIEN", "HARGA SAT.", "JUMLAH (Rp)"])
        hdr = self.tv_ana.header()
        hdr.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        for c, w in ((0, 120), (2, 60), (3, 95), (4, 120), (5, 130)):
            self.tv_ana.setColumnWidth(c, w)
        lay.addWidget(self.tv_ana, 1)

    def _isi_analisa(self):
        tv, e = self.tv_ana, self.e
        tv.clear()
        oh = float(e.s.get("oh") or 0)
        bg_j, bg_t = QColor(_bg_judul()), QColor(_bg_total())
        for a in e.analisa_dipakai:
            bl = e.biaya_langsung(a["kode"])
            ind = QTreeWidgetItem([a["kode"], a["nama"], a["satuan"], "", rp(e.harga_satuan(a["kode"])), ""])
            for c in range(6):
                ind.setBackground(c, bg_j)
                ft = ind.font(c)
                ft.setBold(True)
                ind.setFont(c, ft)
            tv.addTopLevelItem(ind)
            for kh, nama, kat, sat, koef, harga, jml in bl["rinci"]:
                ind.addChild(QTreeWidgetItem([kh, f"[{kat[:1]}] {nama}", sat, f"{koef:g}".replace(".", ","),
                                              rp(harga, 2), rp(jml, 2)]))
            ind.addChild(QTreeWidgetItem(["", "Jumlah biaya langsung", "", "", "", rp(bl["jumlah"], 2)]))
            ind.addChild(QTreeWidgetItem(["", f"Overhead & Profit {pct(oh, 0)}", "", "", "", rp(bl["jumlah"] * oh, 2)]))
            tot_it = QTreeWidgetItem(["", "Harga satuan (dibulatkan)", "", "", "", rp(e.harga_satuan(a["kode"]))])
            for c in range(6):
                tot_it.setBackground(c, bg_t)
                ft = tot_it.font(c)
                ft.setBold(True)
                tot_it.setFont(c, ft)
            ind.addChild(tot_it)

    # ------------------------------------------------------------ JADWAL
    def _tab_jadwal(self, f):
        lay = QVBoxLayout(f)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(8)
        bar = QHBoxLayout()
        lk = QLabel("Klik 2× MULAI / DURASI untuk mengatur sendiri (kosong = otomatis). Periode & tanggal mulai diatur di Setting.")
        lk.setObjectName("kecil")
        bar.addWidget(lk, 1)
        bar.addWidget(ui.buat_tombol("Kembalikan Otomatis", self._jadwal_otomatis))
        lay.addLayout(bar)
        self.tv_jad = QTableWidget()
        self.tv_jad.setEditTriggers(QAbstractItemView.EditTrigger.DoubleClicked | QAbstractItemView.EditTrigger.EditKeyPressed)
        self.tv_jad.itemChanged.connect(self._simpan_jadwal)
        lay.addWidget(self.tv_jad, 1)
        self.cv_jad = ui.KurvaWidget(tinggi=210)
        lay.addWidget(self.cv_jad)
        self.lbl_jad = QLabel("")
        self.lbl_jad.setObjectName("sub")
        lay.addWidget(self.lbl_jad)

    def _isi_jadwal(self):
        e = self.e
        n = e.n_periode
        kol = [("no", "NO", 40, "center"), ("nama", "KELOMPOK PEKERJAAN", 250, "w"), ("bobot", "BOBOT", 72, "e"),
               ("mulai", "MULAI", 60, "center"), ("durasi", "DURASI", 64, "center")] + [
            (f"p{p}", e.label_periode[p - 1] if p - 1 < len(e.label_periode) else str(p), 64, "center")
            for p in range(1, n + 1)
        ]
        tv = self.tv_jad
        self._mengisi = True
        tv.blockSignals(True)
        ui.atur_tabel(tv, kol, baris_tinggi=28)
        tv.setRowCount(len(e.jadwal) + 3)
        for i, b in enumerate(e.jadwal):
            vals = (i + 1, b["nama"], pct(b["bobot"]), f"{b['mulai']}" + ("*" if b["atur"] else ""), b["durasi"],
                    *[("■ " + f"{v * 100:.1f}".replace(".", ",")) if v else "" for v in b["periode"]])
            for c, val in enumerate(vals):
                anc = "center" if c in (0, 3, 4) or c >= 5 else ("e" if c == 2 else "w")
                _set_sel(tv, i, c, val, anc, editable=(c in (3, 4)))
        for idx, (lbl, arr, bg, tbl) in enumerate((
            ("RENCANA PER PERIODE", [pct(v, 1) for v in e.rencana], _bg_total(), True),
            ("KUMULATIF RENCANA", [pct(v, 1) for v in e.rencana_kum], _bg_total(), True),
            ("KUMULATIF (juta Rp)", [rp(v / 1e6, 1) for v in e.rencana_rp], None, False),
        )):
            r = len(e.jadwal) + idx
            vals = ("", lbl, "", "", "", *arr)
            for c, val in enumerate(vals):
                _set_sel(tv, r, c, val, "center" if c >= 5 else "w", warna_bg=bg, tebal=tbl)
        tv.blockSignals(False)
        self._mengisi = False
        self.lbl_jad.setText(e.jadwal_status + "   (* = diatur sendiri)")
        self.cv_jad.atur_data(e.label_periode, [("Rencana", e.rencana_kum, ui.warna("AKSEN"), False)],
                              "Kurva-S Rencana")

    def _simpan_jadwal(self, item):
        if self._mengisi:
            return
        i, col = item.row(), item.column()
        if not (0 <= i < len(self.e.jadwal) and col in (3, 4)):
            return
        kol = "mulai" if col == 3 else "durasi"
        nama = self.e.jadwal[i]["nama"]
        v = angka_id(item.text())
        atur = self.p.setdefault("jadwal", {}).setdefault(nama, {})
        atur[kol] = int(v) if v and v >= 1 else None
        if not atur.get("mulai") and not atur.get("durasi"):
            self.p["jadwal"].pop(nama, None)
        self.ubah()

    def _jadwal_otomatis(self):
        if self.p.get("jadwal") and ui.tanya_ya_tidak(self.app, "Jadwal",
                                                      "Hapus semua pengaturan MULAI / DURASI dan kembali ke jadwal otomatis?"):
            self.p["jadwal"] = {}
            self.ubah()

    # ------------------------------------------------------------ PROGRES
    def _tab_progres(self, f):
        lay = QVBoxLayout(f)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(8)
        lk = QLabel("Isi persen penyelesaian KUMULATIF tiap kelompok per periode (ketik 60 untuk 60%). Klik 2× sel periode untuk mengisi.")
        lk.setObjectName("kecil")
        lay.addWidget(lk)
        self.tv_prog = QTableWidget()
        self.tv_prog.setEditTriggers(QAbstractItemView.EditTrigger.DoubleClicked | QAbstractItemView.EditTrigger.EditKeyPressed)
        self.tv_prog.itemChanged.connect(self._simpan_progres)
        lay.addWidget(self.tv_prog, 1)
        self.cv_prog = ui.KurvaWidget(tinggi=210)
        lay.addWidget(self.cv_prog)
        self.lbl_prog = QLabel("")
        self.lbl_prog.setObjectName("sub")
        lay.addWidget(self.lbl_prog)

    def _isi_progres(self):
        e = self.e
        n = e.n_periode
        kol = [("no", "NO", 40, "center"), ("nama", "KELOMPOK PEKERJAAN", 230, "w"), ("bobot", "BOBOT", 66, "e"),
               ("renc", "RENCANA", 74, "e"), ("real", "REALISASI", 78, "e"), ("dev", "DEVIASI", 74, "e")] + [
            (f"p{p}", e.label_periode[p - 1] if p - 1 < len(e.label_periode) else str(p), 64, "center")
            for p in range(1, n + 1)
        ]
        tv = self.tv_prog
        self._mengisi = True
        tv.blockSignals(True)
        ui.atur_tabel(tv, kol, baris_tinggi=28)
        tv.setRowCount(len(e.progres) + 4)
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
            fg = ui.warna("BAHAYA") if g["deviasi"] < -0.0005 else None
            vals = (i + 1, g["nama"], pct(g["bobot"]), pct(g["rencana"], 1), pct(g["realisasi"], 1),
                    pct(g["deviasi"], 1), *sel)
            for c, val in enumerate(vals):
                anc = "center" if c == 0 or c >= 6 else ("w" if c == 1 else "e")
                _set_sel(tv, i, c, val, anc, editable=(c >= 6), warna_fg=fg)
        for idx, (lbl, arr, bg, tbl) in enumerate((
            ("RENCANA KUMULATIF", [pct(v, 1) for v in e.rencana_kum], _bg_total(), True),
            ("REALISASI KUMULATIF", [pct(v, 1) if v is not None else "" for v in e.real_kum], _bg_total(), True),
            ("DEVIASI", [pct(v, 1) if v is not None else "" for v in e.deviasi], None, False),
            ("NILAI PRESTASI (juta Rp)", [rp(v / 1e6, 1) if v is not None else "" for v in e.prestasi], None, False),
        )):
            r = len(e.progres) + idx
            vals = ("", lbl, "", "", "", "", *arr)
            for c, val in enumerate(vals):
                _set_sel(tv, r, c, val, "center" if c >= 6 else "w", warna_bg=bg, tebal=tbl)
        tv.blockSignals(False)
        self._mengisi = False
        r_p = e.ringkas_progres
        self.lbl_prog.setText(
            f"Periode laporan {e.p_lapor or '-'}:  rencana {pct(r_p['rencana'])}  ·  realisasi {pct(r_p['realisasi'])}  ·  "
            f"deviasi {pct(r_p['deviasi'])}  ·  prestasi {rp(r_p['prestasi'])}  ·  sisa {rp(r_p['sisa'])} — {e.progres_status}"
        )
        self.cv_prog.atur_data(
            e.label_periode,
            [("Rencana", e.rencana_kum, ui.warna("AKSEN"), False),
             ("Realisasi", e.real_kum, ui.warna("BAHAYA"), True)],
            "Kurva-S Rencana vs Realisasi",
        )

    def _simpan_progres(self, item):
        if self._mengisi:
            return
        i, col = item.row(), item.column()
        if not (0 <= i < len(self.e.progres) and col >= 6):
            return
        nama = self.e.progres[i]["nama"]
        p = str(col - 5)
        teks = item.text()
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
        lay = QVBoxLayout(f)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(10)

        g_atas = ui.Grup("Database AHSP (Dipakai Semua Proyek Estimasi)",
                         catatan="Format Excel: tabel HARGA, ANALISA, dan DETAIL (nama sheet bebas).")
        self.lbl_db = QLabel("")
        self.lbl_db.setObjectName("sub")
        self.lbl_db.setWordWrap(True)
        g_atas.lay_isi.addWidget(self.lbl_db)
        bb = QHBoxLayout()
        bb.addWidget(ui.buat_tombol("Impor Database AHSP (Excel)…", self._impor_db, gaya="aksi"))
        bb.addWidget(ui.buat_tombol("Impor Harga…", self._impor_harga))
        bb.addWidget(ui.buat_tombol("Ekspor Excel…", self._ekspor_db))
        bb.addWidget(ui.buat_tombol("Template Kosong…", self._template_db))
        bb.addStretch(1)
        g_atas.lay_isi.addLayout(bb)
        lay.addWidget(g_atas)

        self.nb_db = ui.NotebookSegmen()
        lay.addWidget(self.nb_db, 1)
        fh, fa = QWidget(), QWidget()
        fh.setObjectName("transparan")
        fa.setObjectName("transparan")
        self.nb_db.add(fh, "Harga Upah / Bahan / Alat")
        self.nb_db.add(fa, "Daftar Analisa")
        self.nb_db.berubah.connect(lambda _i: self._isi_database())

        # --- harga
        hl = QVBoxLayout(fh)
        hl.setContentsMargins(0, 0, 0, 0)
        hl.setSpacing(8)
        lp = QHBoxLayout()
        lp.addWidget(QLabel("Daftar harga"))
        self.cb_lapis = QComboBox()
        self.cb_lapis.addItems([LAPIS_DASAR, LAPIS_PROYEK])
        self.cb_lapis.setMinimumWidth(240)
        self.cb_lapis.currentTextChanged.connect(lambda val: self._pilih_lapis(val))
        lp.addWidget(self.cb_lapis)
        lp.addWidget(ui.buat_tombol("+ Daerah Baru…", self._daerah_baru, gaya="lembut"))
        lp.addWidget(ui.buat_tombol("Ganti Nama…", self._ganti_nama_daerah))
        lp.addWidget(ui.buat_tombol("Hapus Daerah", self._hapus_daerah, gaya="bahaya"))
        lp.addWidget(ui.buat_tombol("Kosongkan…", self._kosongkan_lapis))
        lp.addStretch(1)
        hl.addLayout(lp)

        self.lbl_lapis = QLabel("")
        self.lbl_lapis.setObjectName("kecil")
        self.lbl_lapis.setWordWrap(True)
        hl.addWidget(self.lbl_lapis)

        tengah = QHBoxLayout()
        tengah.addWidget(QLabel("Cari"))
        self.e_cari_h = QLineEdit()
        self.e_cari_h.setFixedWidth(200)
        self.e_cari_h.textChanged.connect(lambda *_: self._tmr_h.start(250))
        tengah.addWidget(self.e_cari_h)
        self.cb_kat_h = QComboBox()
        self.cb_kat_h.addItems(["Semua", "Upah", "Bahan", "Alat"])
        self.cb_kat_h.currentTextChanged.connect(lambda *_: self._isi_database())
        tengah.addWidget(self.cb_kat_h)
        self.cb_filter_h = QComboBox()
        self.cb_filter_h.addItems(["Semua komponen", "Dipakai proyek ini", "Belum berharga (dipakai proyek)",
                                   "Buatan sendiri", "Beda dari harga dasar"])
        self.cb_filter_h.currentTextChanged.connect(lambda *_: self._isi_database())
        tengah.addWidget(self.cb_filter_h)
        tengah.addStretch(1)
        tengah.addWidget(ui.buat_tombol("+ Komponen Baru…",
                                        lambda: KomponenBaru(self, lambda _k: self._isi_database()).exec(), gaya="aksi"))
        tengah.addWidget(ui.buat_tombol("Hapus", self._hapus_harga, gaya="bahaya"))
        hl.addLayout(tengah)

        self._kol_h = [
            ("kode", "KODE", 84, "w"), ("kat", "KATEGORI", 82, "center"), ("nama", "NAMA KOMPONEN", 300, "w"),
            ("sat", "SATUAN", 68, "center"), ("dasar", "HARGA DASAR", 112, "e"), ("harga", "HARGA (Rp)", 118, "e"),
            ("laku", "BERLAKU", 112, "e"), ("pakai", "DIPAKAI", 68, "e"),
        ]
        self.tv_h = _buat_tabel(self._kol_h, stretch_kol=("nama",))
        self.tv_h.setEditTriggers(QAbstractItemView.EditTrigger.DoubleClicked | QAbstractItemView.EditTrigger.EditKeyPressed)
        self.tv_h.itemChanged.connect(self._simpan_harga)
        hl.addWidget(self.tv_h, 1)
        self._h_kodes = []

        # --- analisa
        al = QVBoxLayout(fa)
        al.setContentsMargins(0, 0, 0, 0)
        al.setSpacing(8)
        ta = QHBoxLayout()
        ta.addWidget(QLabel("Cari"))
        self.e_cari_a = QLineEdit()
        self.e_cari_a.setFixedWidth(240)
        self.e_cari_a.textChanged.connect(lambda *_: self._tmr_a.start(280))
        ta.addWidget(self.e_cari_a)
        self.cb_buatan_a = QCheckBox("Hanya buatan / ubahan saya")
        self.cb_buatan_a.toggled.connect(lambda *_: self._isi_daftar_analisa())
        ta.addWidget(self.cb_buatan_a)
        ta.addStretch(1)
        ta.addWidget(ui.buat_tombol("+ Analisa Baru…", lambda: JendelaAnalisa(self, None).exec(), gaya="aksi"))
        ta.addWidget(ui.buat_tombol("Edit…", lambda: self._buka_analisa()))
        ta.addWidget(ui.buat_tombol("Duplikat & Ubah…", lambda: self._buka_analisa(salin=True)))
        ta.addWidget(ui.buat_tombol("Hapus", self._hapus_analisa, gaya="bahaya"))
        al.addLayout(ta)

        self._kol_a = [
            ("kode", "KODE", 104, "w"), ("nama", "NAMA ANALISA", 450, "w"), ("sat", "SAT", 64, "center"),
            ("divisi", "DIVISI", 200, "w"), ("n", "KOMPONEN", 82, "center"), ("harga", "HARGA SATUAN", 122, "e"),
        ]
        self.tv_a = _buat_tabel(self._kol_a, stretch_kol=("nama",))
        self.tv_a.cellDoubleClicked.connect(lambda *_: self._buka_analisa())
        al.addWidget(self.tv_a, 1)
        self._a_kodes = []

    def _info_db(self):
        r = edb.ringkas(self.db)
        if not r["analisa"]:
            return "Database AHSP masih KOSONG. Klik 'Impor Database AHSP (Excel)…' lalu pilih workbook AHSP Anda."
        return (f"{r['analisa']:,} analisa  ·  {r['harga']:,} komponen harga  ·  {r['tanpa_harga']:,} komponen dipakai "
                f"analisa belum berharga  ·  {r['daerah']} daftar harga daerah  |  Sumber: {r['sumber']} ({r['diimpor']})").replace(",", ".")

    def _isi_database(self):
        self.lbl_db.setText(self._info_db())
        self._info_lapis()
        tv = self.tv_h
        cari = self.e_cari_h.text().strip().lower()
        kat = self.cb_kat_h.currentText()
        filt = self.cb_filter_h.currentText()
        pakai = {z["kode"] for z in self.e.kebutuhan} if self.e else set()
        baris = []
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
            baris.append(h)
            if len(baris) >= 3000:
                break
        self._mengisi = True
        tv.blockSignals(True)
        tv.setRowCount(len(baris))
        self._h_kodes = []
        for r, h in enumerate(baris):
            self._h_kodes.append(h["kode"])
            self._isi_baris_h(r, h, pakai)
        tv.blockSignals(False)
        self._mengisi = False
        if self.nb_db.index() == 1:
            self._isi_daftar_analisa()

    def _isi_baris_h(self, r, h, pakai):
        vals = self._nilai_h(h)
        fg = self._warna_h(h, pakai)
        for c, ((_, _, _, anc), val) in enumerate(zip(self._kol_h, vals)):
            _set_sel(self.tv_h, r, c, val, anc, editable=(c in (1, 2, 3, 5)), warna_fg=fg)

    def _nilai_h(self, h):
        lap = self.harga_lapis(h["kode"])
        laku = self.e.harga_komp(h["kode"]) if self.e else float(h.get("harga") or 0)
        return (h["kode"], h["kategori"], h["nama"], h["satuan"], rp(h.get("harga")) if h.get("harga") else "",
                rp(lap) if lap is not None else "", rp(laku) if laku else "", f"{h.get('dipakai', 0)}×")

    def _warna_h(self, h, pakai):
        if self.e and h["kode"] in pakai and not self.e.harga_komp(h["kode"]):
            return ui.warna("BAHAYA")
        if self.e and self.e.sumber_harga(h["kode"]) != "dasar":
            return ui.warna("AKSEN")
        return None

    def _daerah_lapis(self):
        return self.lapis[len(AWAL_DAERAH):] if self.lapis.startswith(AWAL_DAERAH) else None

    def harga_lapis(self, kode):
        if self.lapis == LAPIS_PROYEK:
            v = (self.p or {}).get("harga", {}).get(kode)
        elif self._daerah_lapis() is not None:
            v = (self.db.get("daerah") or {}).get(self._daerah_lapis(), {}).get(kode)
        else:
            h = next((x for x in self.db["harga"] if x["kode"] == kode), None)
            v = h.get("harga") if h else None
        return float(v) if v not in (None, "") else None

    def set_harga(self, kode, v):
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
        dae = self.e.daerah if self.e else ""
        self._pilih_lapis(AWAL_DAERAH + dae if dae else LAPIS_DASAR, isi=False)

    def _pilih_lapis(self, nilai, isi=True):
        nilai = nilai if (nilai in (LAPIS_DASAR, LAPIS_PROYEK) or (nilai.startswith(AWAL_DAERAH) and nilai[
            len(AWAL_DAERAH):] in (self.db.get("daerah") or {}))) else LAPIS_DASAR
        self.lapis = nilai
        self.cb_lapis.blockSignals(True)
        self.cb_lapis.clear()
        self.cb_lapis.addItems([LAPIS_DASAR] + [AWAL_DAERAH + d for d in edb.daftar_daerah(self.db)] + [LAPIS_PROYEK])
        self.cb_lapis.setCurrentText(nilai)
        self.cb_lapis.blockSignals(False)
        hdr_h = "HARGA DASAR" if nilai == LAPIS_DASAR else "HARGA PROYEK" if nilai == LAPIS_PROYEK else "HARGA DAERAH"
        it = self.tv_h.horizontalHeaderItem(5)
        if it:
            it.setText(hdr_h)
        self._info_lapis()
        if isi:
            self._isi_database()

    def _info_lapis(self):
        dae = self._daerah_lapis()
        e = self.e
        pakai = f"Proyek terbuka memakai: {e.daerah or 'harga dasar'}" + (
            f" + {len(self.p.get('harga') or {})} harga khusus proyek" if self.p and self.p.get("harga") else "") if e else ""
        if self.lapis == LAPIS_DASAR:
            t = "Mengedit HARGA DASAR — berlaku untuk semua proyek."
        elif self.lapis == LAPIS_PROYEK:
            t = f"Mengedit HARGA KHUSUS PROYEK '{(self.p or {}).get('nama', '')}' ({len((self.p or {}).get('harga') or {})} komponen)."
        else:
            n = len((self.db.get("daerah") or {}).get(dae) or {})
            t = f"Mengedit HARGA DAERAH '{dae}' ({n} komponen diisi; sisanya ikut harga dasar)."
            if e and e.daerah != dae:
                t += "  (Proyek yang dibuka TIDAK memakai daerah ini.)"
        self.lbl_lapis.setText(f"{t}\n{pakai}")

    def _daerah_baru(self):
        if not self.db.get("harga"):
            ui.peringatan(self.app, "Daerah", "Impor database AHSP dulu.")
            return
        nama = self._tanya("Daerah Baru", "Nama daerah / daftar harga (mis. 'Kab. X 2026'):")
        if not nama:
            return
        salin = self._daerah_lapis()
        if salin and not ui.tanya_ya_tidak(self.app, "Daerah Baru",
                                           f"Salin isian harga dari daerah '{salin}'?\n\nTidak = mulai kosong."):
            salin = None
        dibuat = edb.daerah_baru(self.db, nama, salin)
        if not dibuat:
            ui.peringatan(self.app, "Daerah", "Nama kosong atau sudah dipakai.")
            return
        edb.simpan(self.folder, self.db)
        self._isi_setting()
        self._pilih_lapis(AWAL_DAERAH + dibuat)
        if self.p and not (self.p.get("setting") or {}).get("daerah") and ui.tanya_ya_tidak(
                self.app, "Daerah Baru", f"Pakai daerah '{dibuat}' untuk proyek yang sedang dibuka?"):
            self.p.setdefault("setting", {})["daerah"] = dibuat
            self._isi_setting()
            self.ubah()
            self._pilih_lapis(AWAL_DAERAH + dibuat)

    def _ganti_nama_daerah(self):
        dae = self._daerah_lapis()
        if dae is None:
            ui.info(self.app, "Daerah", "Pilih daftar harga daerah dulu.")
            return
        baru = self._tanya("Ganti Nama Daerah", "Nama baru:", dae)
        if not baru or baru == dae:
            return
        if not edb.ganti_nama_daerah(self.db, dae, baru):
            ui.peringatan(self.app, "Daerah", "Nama kosong atau sudah dipakai.")
            return
        baru = " ".join(baru.split())
        edb.simpan(self.folder, self.db)
        n = self._ganti_daerah_proyek(dae, baru)
        self._isi_setting()
        self.hitung()
        self._pilih_lapis(AWAL_DAERAH + baru)
        if n:
            ui.info(self.app, "Daerah", f"{n} proyek ikut memakai nama daerah baru.")

    def _ganti_daerah_proyek(self, lama, baru):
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
            ui.info(self.app, "Daerah", "Pilih daftar harga daerah dulu.")
            return
        pakai = [x["nama"] for x in self.gudang.daftar() if
                 ((self.p if x["id"] == self.pid else self.gudang.baca(x["id"])) or {}).get("setting", {}).get("daerah") == dae]
        teks = f"Hapus daftar harga daerah '{dae}'?"
        if pakai:
            teks += f"\n\nDipakai {len(pakai)} proyek; proyek tersebut kembali memakai harga dasar."
        if not ui.tanya_ya_tidak(self.app, "Hapus Daerah", teks, peringatan_ikon=True):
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
            ui.info(self.app, "Kosongkan", "Harga dasar tidak bisa dikosongkan sekaligus.")
            return
        if not ui.tanya_ya_tidak(self.app, "Kosongkan", f"Hapus semua isian {self.nama_lapis()}?", peringatan_ikon=True):
            return
        if dae is not None:
            self.db["daerah"][dae] = {}
            self._simpan_db()
        elif self.p is not None:
            self.p["harga"] = {}
            self.ubah(segarkan=False)
        self._pilih_lapis(self.lapis)

    def _simpan_harga(self, item):
        if self._mengisi:
            return
        r, col = item.row(), item.column()
        if not (0 <= r < len(self._h_kodes)):
            return
        kode = self._h_kodes[r]
        h = next((x for x in self.db["harga"] if x["kode"] == kode), None)
        if h is None:
            return
        teks = item.text().strip()
        kol = {1: "kat", 2: "nama", 3: "sat", 5: "harga"}.get(col)
        if kol == "harga":
            v = harga_id(teks)
            if self.lapis != LAPIS_DASAR and (v is None or v <= 0):
                v = None
            self.set_harga(kode, v)
        elif kol == "kat":
            k = edb.kategori(teks)
            if not k:
                ui.peringatan(self.app, "Kategori", "Isi Upah, Bahan, atau Alat.")
                self._isi_database()
                return
            h["kategori"] = k
            h["diubah"] = True
            self._simpan_db()
        elif kol == "nama" and teks:
            h["nama"] = teks
            h["diubah"] = True
            self._simpan_db()
        elif kol == "sat":
            h["satuan"] = teks
            h["diubah"] = True
            self._simpan_db()
        pakai = {z["kode"] for z in self.e.kebutuhan} if self.e else set()
        self._mengisi = True
        self.tv_h.blockSignals(True)
        self._isi_baris_h(r, h, pakai)
        self.tv_h.blockSignals(False)
        self._mengisi = False
        self._info_lapis()
        self._label()

    def _simpan_db(self):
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
        r = self.tv_h.currentRow()
        if not (0 <= r < len(self._h_kodes)):
            return
        kode = self._h_kodes[r]
        pakai = edb.pemakai_harga(self.db, kode)
        if pakai:
            ui.peringatan(self.app, "Hapus Komponen", f"Komponen {kode} masih dipakai {len(pakai)} analisa.")
            return
        if ui.tanya_ya_tidak(self.app, "Hapus Komponen", f"Hapus komponen {kode} dari database?"):
            self.db["harga"] = [h for h in self.db["harga"] if h["kode"] != kode]
            self._simpan_db()
            self._isi_database()

    def _isi_daftar_analisa(self):
        tv = self.tv_a
        cari = self.e_cari_a.text().strip().lower()
        baris = []
        for a in self.db.get("analisa", []):
            if self.cb_buatan_a.isChecked() and not a.get("buatan"):
                continue
            if cari and cari not in a["nama"].lower() and not a["kode"].lower().startswith(cari):
                continue
            baris.append(a)
            if len(baris) >= 1500:
                break
        tv.setRowCount(len(baris))
        self._a_kodes = []
        for r, a in enumerate(baris):
            self._a_kodes.append(a["kode"])
            fg = ui.warna("AKSEN") if a.get("buatan") else None
            vals = (a["kode"], a["nama"], a["satuan"], a.get("divisi", ""), len(a["komponen"]),
                    rp(self.e.harga_satuan(a["kode"])) if self.e else "")
            for c, ((_, _, _, anc), val) in enumerate(zip(self._kol_a, vals)):
                tv.setItem(r, c, ui.item_tabel(val, anc, warna_fg=fg))

    def _buka_analisa(self, salin=False):
        r = self.tv_a.currentRow()
        if 0 <= r < len(self._a_kodes):
            JendelaAnalisa(self, self._a_kodes[r], salin=salin).exec()

    def _hapus_analisa(self):
        r = self.tv_a.currentRow()
        if not (0 <= r < len(self._a_kodes)):
            return
        kode = self._a_kodes[r]
        dipakai = [b for b in (self.p or {}).get("rab", []) if b.get("kode") == kode]
        pesan = f"Hapus analisa {kode} dari database?" + (
            f"\n\nDipakai {len(dipakai)} baris RAB di proyek yang dibuka." if dipakai else "")
        if not ui.tanya_ya_tidak(self.app, "Hapus Analisa", pesan, peringatan_ikon=True):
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
        ui.info(self.app, "Database AHSP", pesan)

    def _impor_db(self):
        p, _ = QFileDialog.getOpenFileName(self.app, "Pilih workbook database AHSP (Excel)", "", "Excel (*.xlsx *.xlsm)")
        if not p:
            return
        if self.db.get("analisa") and not ui.tanya_ya_tidak(
                self.app, "Impor Database", "Database AHSP akan diganti seluruhnya. Lanjut?"):
            return
        bawa_harga = bool(self.db.get("analisa")) and ui.tanya_ya_tidak(
            self.app, "Impor Database", "Pertahankan harga yang sudah Anda isi untuk komponen berkode sama?")
        lama = self.db

        def selesai(db):
            n_a, n_h = edb.pertahankan_isian(lama, db, harga=bawa_harga)
            r = edb.ringkas(db)
            self._set_db(db, f"Database diimpor dari {os.path.basename(p)}:\n{r['analisa']} analisa, {r['harga']} "
                             f"komponen.\nDipertahankan: {n_a} analisa buatan, {n_h} harga.")

        _DialogTunggu(self.app, "Membaca database AHSP…", lambda: edb.baca_excel(p), selesai).exec()

    def _impor_harga(self):
        if not self.db.get("analisa"):
            ui.peringatan(self.app, "Impor Harga", "Impor database AHSP dulu.")
            return
        dae = self._daerah_lapis()
        if self.lapis == LAPIS_PROYEK:
            ui.info(self.app, "Impor Harga", "Pilih harga dasar atau daftar harga daerah.")
            return
        p, _ = QFileDialog.getOpenFileName(self.app, f"Impor tabel HARGA ke {self.nama_lapis()}", "", "Excel (*.xlsx *.xlsm)")
        if not p:
            return

        def selesai(baru):
            if dae is not None:
                n = edb.gabung_harga_daerah(self.db, dae, baru)
                self._set_db(self.db, f"{n} harga daerah '{dae}' diisi dari {os.path.basename(p)}.")
                return
            n = edb.gabung_harga(self.db, baru)
            self._set_db(self.db, f"{n} harga diperbarui dari {os.path.basename(p)}.")

        _DialogTunggu(self.app, "Membaca harga…", lambda: edb.baca_excel(p), selesai).exec()

    def _ekspor_db(self):
        p, _ = QFileDialog.getSaveFileName(self.app, "Simpan database AHSP ke Excel", "Database AHSP.xlsx", "Excel (*.xlsx)")
        if p:
            _DialogTunggu(self.app, "Menulis Excel…", lambda: edb.tulis_excel(self.db, p),
                          lambda _: ui.info(self.app, "Ekspor", f"Tersimpan:\n{p}")).exec()

    def _template_db(self):
        p, _ = QFileDialog.getSaveFileName(self.app, "Simpan template database AHSP",
                                           "Template Database AHSP.xlsx", "Excel (*.xlsx)")
        if p:
            edb.buat_template(p)
            ui.info(self.app, "Template", f"Template tersimpan:\n{p}")

    # ------------------------------------------------------------ ekspor
    def ekspor(self, pdf=False):
        if not self.e:
            return
        self.simpan_sekarang()
        awal = self.p.get("output") or ""
        folder = QFileDialog.getExistingDirectory(self.app, "Pilih folder hasil estimasi",
                                                  awal if os.path.isdir(awal) else "")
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
            if ui.tanya_ya_tidak(self.app, "Ekspor", f"Tersimpan:\n{hasil}\n\nBuka file sekarang?"):
                try:
                    os.startfile(hasil)  # noqa: S606
                except AttributeError:
                    subprocess.Popen(["xdg-open", hasil])

        _DialogTunggu(self.app, "Membuat PDF…" if pdf else "Menulis Excel…", kerja, selesai).exec()


# ------------------------------------------------------------------ editor database
class KomponenBaru(QDialog):
    """Tambah komponen harga baru ke database."""

    def __init__(self, h, callback=None, parent=None):
        super().__init__(parent or h.app)
        self.h, self.callback = h, callback
        ui.pasang_ikon(self)
        self.setWindowTitle("Komponen Harga Baru")
        self.resize(480, 260)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(20, 18, 20, 18)
        lay.setSpacing(10)
        grid = QGridLayout()
        self.cb_kat = QComboBox()
        self.cb_kat.addItems(["Upah", "Bahan", "Alat"])
        self.cb_kat.setCurrentText("Bahan")
        self.e_nama = QLineEdit()
        self.e_sat = QLineEdit()
        self.e_harga = QLineEdit()
        self.e_kode = QLineEdit()
        for i, (lab, w) in enumerate((
            ("Kategori", self.cb_kat), ("Nama komponen", self.e_nama), ("Satuan", self.e_sat),
            ("Harga (Rp)", self.e_harga), ("Kode (opsional)", self.e_kode),
        )):
            grid.addWidget(QLabel(lab), i, 0)
            grid.addWidget(w, i, 1)
        grid.setColumnStretch(1, 1)
        lay.addLayout(grid)
        lk = QLabel('Contoh: Bahan · Pipa PVC 3" · batang · 125000')
        lk.setObjectName("kecil")
        lay.addWidget(lk)
        bb = QHBoxLayout()
        bb.addStretch(1)
        bb.addWidget(ui.buat_tombol("Batal", self.reject))
        bb.addWidget(ui.buat_tombol("Simpan", self.simpan, gaya="aksi"))
        lay.addLayout(bb)

    def simpan(self):
        db = self.h.db
        nama = " ".join(self.e_nama.text().split())
        if not nama:
            ui.peringatan(self, "Komponen", "Nama komponen belum diisi.")
            return
        kat = self.cb_kat.currentText() or "Bahan"
        kode = self.e_kode.text().strip() or edb.kode_harga_baru(db, kat)
        if any(x["kode"] == kode for x in db["harga"]):
            ui.peringatan(self, "Komponen", f"Kode {kode} sudah dipakai komponen lain.")
            return
        db["harga"].append({
            "kode": kode, "kategori": kat, "nama": nama, "satuan": self.e_sat.text().strip(),
            "harga": harga_id(self.e_harga.text()) or 0.0, "dipakai": 0, "buatan": True,
        })
        self.h._simpan_db()
        self.accept()
        if self.callback:
            self.callback(kode)


class PilihHarga(QDialog):
    """Pilih komponen dari daftar harga database."""

    def __init__(self, h, callback, parent=None):
        super().__init__(parent or h.app)
        self.h, self.callback = h, callback
        ui.pasang_ikon(self)
        self.setWindowTitle("Pilih Komponen Harga")
        self.resize(840, 520)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(18, 16, 18, 16)
        lay.setSpacing(10)
        bar = QHBoxLayout()
        bar.addWidget(QLabel("Cari"))
        self.e_cari = QLineEdit()
        self.e_cari.textChanged.connect(lambda *_: self.isi())
        bar.addWidget(self.e_cari, 1)
        self.cb_kat = QComboBox()
        self.cb_kat.addItems(["Semua", "Upah", "Bahan", "Alat"])
        self.cb_kat.currentTextChanged.connect(lambda *_: self.isi())
        bar.addWidget(self.cb_kat)
        bar.addWidget(ui.buat_tombol("+ Komponen Baru…",
                                     lambda: KomponenBaru(self.h, self._pilih_kode, parent=self).exec(), gaya="lembut"))
        lay.addLayout(bar)

        self._kol = [("kode", "KODE", 84, "w"), ("kat", "KATEGORI", 82, "center"),
                     ("nama", "NAMA", 400, "w"), ("sat", "SAT", 70, "center"), ("harga", "HARGA", 110, "e")]
        self.tv = _buat_tabel(self._kol, stretch_kol=("nama",))
        self.tv.cellDoubleClicked.connect(lambda *_: self.pilih())
        lay.addWidget(self.tv, 1)

        bb = QHBoxLayout()
        bb.addStretch(1)
        bb.addWidget(ui.buat_tombol("Batal", self.reject))
        bb.addWidget(ui.buat_tombol("Pilih", self.pilih, gaya="aksi"))
        lay.addLayout(bb)
        self._kodes = []
        self.isi()
        self.e_cari.setFocus()

    def isi(self):
        cari, kat = self.e_cari.text().strip().lower(), self.cb_kat.currentText()
        baris = []
        for x in self.h.db.get("harga", []):
            if kat != "Semua" and x["kategori"] != kat:
                continue
            if cari and cari not in x["nama"].lower() and cari not in x["kode"].lower():
                continue
            baris.append(x)
            if len(baris) >= 1000:
                break
        self.tv.setRowCount(len(baris))
        self._kodes = []
        for r, x in enumerate(baris):
            self._kodes.append(x["kode"])
            hg = self.h.e.harga_komp(x["kode"]) if self.h.e else float(x.get("harga") or 0)
            vals = (x["kode"], x["kategori"], x["nama"], x["satuan"], rp(hg) if hg else "")
            for c, ((_, _, _, anc), val) in enumerate(zip(self._kol, vals)):
                self.tv.setItem(r, c, ui.item_tabel(val, anc))

    def _pilih_kode(self, kode):
        self.accept()
        self.callback(kode)

    def pilih(self):
        r = self.tv.currentRow()
        if 0 <= r < len(self._kodes):
            self._pilih_kode(self._kodes[r])


class JendelaAnalisa(QDialog):
    """Buat / ubah analisa harga satuan."""

    def __init__(self, h, kode=None, salin=False, uraian="", pakai=None):
        super().__init__(h.app)
        self.h, self.pakai = h, pakai
        self._mengisi = False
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
        ui.pasang_ikon(self)
        self.setWindowTitle(("Ubah Analisa " + self.kode_lama) if self.kode_lama else "Analisa Baru")
        self.resize(1060, 640)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(18, 16, 18, 16)
        lay.setSpacing(10)

        g = QGridLayout()
        self.ed = {}
        for k, lab, r, c, span in (
            ("kode", "Kode", 0, 0, 1), ("satuan", "Satuan", 0, 2, 1), ("nama", "Nama pekerjaan", 1, 0, 3),
            ("divisi", "Divisi", 2, 0, 1), ("kelompok", "Kelompok", 2, 2, 1),
        ):
            g.addWidget(QLabel(lab), r, c)
            ed = QLineEdit(self.a.get(k, ""))
            self.ed[k] = ed
            g.addWidget(ed, r, c + 1, 1, span)
        g.setColumnStretch(1, 2)
        g.setColumnStretch(3, 1)
        lay.addLayout(g)

        bar = QHBoxLayout()
        bar.addWidget(ui.buat_tombol("+ Dari Daftar Harga…",
                                     lambda: PilihHarga(self.h, self._tambah, parent=self).exec(), gaya="aksi"))
        bar.addWidget(ui.buat_tombol("+ Komponen Baru…",
                                     lambda: KomponenBaru(self.h, self._tambah, parent=self).exec(), gaya="lembut"))
        bar.addWidget(ui.buat_tombol("Hapus Komponen", self._hapus, gaya="bahaya"))
        bar.addWidget(ui.buat_tombol("▲", lambda: self._geser(-1)))
        bar.addWidget(ui.buat_tombol("▼", lambda: self._geser(1)))
        lk = QLabel(f"Klik 2× KOEFISIEN atau HARGA untuk ubah. Harga disimpan ke {h.nama_lapis()}.")
        lk.setObjectName("kecil")
        bar.addWidget(lk, 1)
        lay.addLayout(bar)

        self._kol = [("kode", "KODE", 84, "w"), ("kat", "KATEGORI", 82, "center"), ("nama", "KOMPONEN", 360, "w"),
                     ("sat", "SAT", 62, "center"), ("koef", "KOEFISIEN", 100, "e"),
                     ("harga", "HARGA SAT.", 120, "e"), ("jml", "JUMLAH", 120, "e")]
        self.tv = _buat_tabel(self._kol, stretch_kol=("nama",))
        self.tv.setEditTriggers(QAbstractItemView.EditTrigger.DoubleClicked | QAbstractItemView.EditTrigger.EditKeyPressed)
        self.tv.itemChanged.connect(self._ubah_sel)
        lay.addWidget(self.tv, 1)

        bb = QHBoxLayout()
        self.lbl = QLabel("")
        self.lbl.setObjectName("sub")
        bb.addWidget(self.lbl, 1)
        bb.addWidget(ui.buat_tombol("Batal", self.reject))
        bb.addWidget(ui.buat_tombol("Simpan", self.simpan, gaya="aksi"))
        lay.addLayout(bb)
        self.isi()

    def _harga(self, kh):
        if str(kh).startswith("→") and kh[1:] in self.h.e.A:
            return self.h.e.biaya_langsung(kh[1:])["jumlah"]
        return self.h.e.harga_komp(kh) if self.h.e else 0.0

    def isi(self):
        cur = self.tv.currentRow()
        self._mengisi = True
        self.tv.blockSignals(True)
        self.tv.setRowCount(len(self.a["komponen"]))
        tot = {"Upah": 0.0, "Bahan": 0.0, "Alat": 0.0}
        for i, (kh, koef, kat, nama, sat) in enumerate(self.a["komponen"]):
            hg = self._harga(kh)
            jml = eh.rnd(koef * hg, 2)
            tot[kat if kat in tot else "Bahan"] += jml
            fg = ui.warna("BAHAYA") if hg <= 0 else None
            vals = (kh, kat, nama, sat, f"{koef:g}".replace(".", ","), rp(hg, 2), rp(jml, 2))
            for c, ((_, _, _, anc), val) in enumerate(zip(self._kol, vals)):
                _set_sel(self.tv, i, c, val, anc, editable=(c in (4, 5)), warna_fg=fg)
        self.tv.blockSignals(False)
        self._mengisi = False
        if 0 <= cur < len(self.a["komponen"]):
            self.tv.selectRow(cur)
        st = self.h.e.s
        bl = sum(tot.values())
        b = max(float(st.get("bulat") or 1), 1)
        hs = eh.rnd(bl * (1 + float(st.get("oh") or 0)) / b, 0) * b
        self.lbl.setText(f"Upah {rp(tot['Upah'], 2)}  ·  Bahan {rp(tot['Bahan'], 2)}  ·  Alat {rp(tot['Alat'], 2)}"
                         f"  ·  Biaya langsung {rp(bl, 2)}  →  harga satuan (+ O&P {pct(st.get('oh') or 0, 0)}) {rp(hs)}")

    def _tambah(self, kode):
        x = next((y for y in self.h.db["harga"] if y["kode"] == kode), None)
        if not x:
            return
        self.a["komponen"].append([kode, 1.0, x["kategori"], x["nama"], x["satuan"]])
        urut = {"Upah": 0, "Bahan": 1, "Alat": 2}
        self.a["komponen"].sort(key=lambda k: urut.get(k[2], 1))
        self.isi()
        i = next(j for j, k in enumerate(self.a["komponen"]) if k[0] == kode)
        self.tv.selectRow(i)

    def _hapus(self):
        r = self.tv.currentRow()
        if 0 <= r < len(self.a["komponen"]):
            del self.a["komponen"][r]
            self.isi()

    def _geser(self, arah):
        i = self.tv.currentRow()
        j = i + arah
        if 0 <= i < len(self.a["komponen"]) and 0 <= j < len(self.a["komponen"]):
            k = self.a["komponen"]
            k[i], k[j] = k[j], k[i]
            self.isi()
            self.tv.selectRow(j)

    def _ubah_sel(self, item):
        if self._mengisi:
            return
        i, col = item.row(), item.column()
        if not (0 <= i < len(self.a["komponen"]) and col in (4, 5)):
            return
        k = self.a["komponen"][i]
        kol = "koef" if col == 4 else "harga"
        v = harga_id(item.text()) if kol == "harga" else angka_id(item.text())
        if kol == "koef":
            if v is not None and v >= 0:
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
            a[k] = " ".join(self.ed[k].text().split())
        if not a["kode"] or not a["nama"]:
            ui.peringatan(self, "Analisa", "Kode dan nama pekerjaan wajib diisi.")
            return
        if not a["satuan"]:
            ui.peringatan(self, "Analisa", "Satuan pekerjaan belum diisi (mis. m2, m3, bh, ls).")
            return
        if a["kode"] != self.kode_lama and any(x["kode"] == a["kode"] for x in db["analisa"]):
            ui.peringatan(self, "Analisa", f"Kode {a['kode']} sudah dipakai analisa lain.")
            return
        if not a["komponen"] and not ui.tanya_ya_tidak(self, "Analisa", "Analisa belum punya komponen (harga 0). Tetap simpan?"):
            return
        edb.simpan_analisa(db, a, self.kode_lama)
        lain = []
        if self.kode_lama and a["kode"] != self.kode_lama:
            edb.ganti_rujukan_analisa(db, self.kode_lama, a["kode"])
            edb.ganti_kode_rab(self.h.p, self.kode_lama, a["kode"])
            try:
                lain = self.h.gudang.ganti_kode(self.kode_lama, a["kode"], kecuali=self.h.pid)
            except OSError as ex:
                ui.peringatan(self, "Analisa", f"Sebagian proyek lain gagal diperbarui:\n{ex}")
        self.h._simpan_db()
        self.h.ubah()
        baru = self.kode_lama is None
        if lain:
            ui.info(self, "Analisa", f"Kode {self.kode_lama} → {a['kode']} diperbarui di {len(lain)} proyek lain.")
        self.accept()
        if baru and self.pakai:
            self.pakai(a["kode"])
        try:
            self.h._isi_database()
        except Exception:  # noqa: BLE001
            pass
