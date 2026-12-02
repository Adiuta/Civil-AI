#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Dialog modul Laporan Fisik (PySide6): PilihSheet, JendelaLengkap, JendelaKurvaS, JendelaCCO, JendelaMasukan, JendelaGenerate."""
import datetime as dt
import json
import os
import threading

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QButtonGroup,
    QCheckBox,
    QComboBox,
    QDialog,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QRadioButton,
    QScrollArea,
    QSpinBox,
    QTableWidget,
    QVBoxLayout,
    QWidget,
)

import buat_laporan as bl
import ui

KOP = (("kop_dinas", "Kop dinas", "--kop-dinas"), ("kop_kontraktor", "Kop kontraktor", "--kop-kontraktor"),
       ("kop_pengawas", "Kop pengawas", "--kop-pengawas"))
HARI_ID = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"]
TANPA_AI = "Tanpa AI (kalimat baku)"


def _cfg_f(app):
    return app.cfg_fisik() if hasattr(app, "cfg_fisik") else app.cfg


def _simpan_f(app):
    if hasattr(app, "simpan_fisik"):
        app.simpan_fisik()
    else:
        app._simpan()


def _file_proyek(app, nilai_tersimpan="", ada_simpan=False):
    """Kembalikan (path_file, default_gabung) memakai file proyek fisik aktif bila ada."""
    fk = _cfg_f(app).get("file_kerja", "") or ""
    p = nilai_tersimpan or fk
    if not (p and os.path.isfile(p)) and fk and os.path.isfile(fk):
        p = fk
    ada_file = bool(p and os.path.isfile(p))
    return p, (ada_file and not ada_simpan) or False


def arg_logo(app, kop=None):
    """Argumen CLI gambar kop dinas / kontraktor / pengawas untuk sampul."""
    a, c = [], _cfg_f(app).get("lengkap", {})
    for key, _, opsi in KOP:
        p = (kop or {}).get(key, c.get(key, "")) or ""
        if p and os.path.exists(p):
            a += [opsi, p]
    return a


class PilihSheet(QDialog):
    """Tanya sheet mana yang dipakai sebagai RAB/MC-0. self.hasil = nama sheet atau None."""

    def __init__(self, induk, nama_file, daftar, terakhir="", jenis="RAB"):
        super().__init__(induk)
        self.hasil = None
        self.kelompok = None
        self.daftar = daftar
        self.terakhir = terakhir
        ui.pasang_ikon(self)
        self.setWindowTitle(f"Pilih Sheet {jenis}")
        self.resize(680, 520)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(18, 16, 18, 16)
        lay.setSpacing(10)

        jdl = QLabel(f"Pilih Sheet {jenis} di '{nama_file}'")
        jdl.setStyleSheet("font-size: 16px; font-weight: 700;")
        sub = QLabel("✓ = tabel (kolom volume / satuan / harga) terdeteksi. Pilihan otomatis sudah ditandai; ganti bila salah.")
        sub.setObjectName("sub")
        sub.setWordWrap(True)
        lay.addWidget(jdl)
        lay.addWidget(sub)

        self.tv = QTableWidget()
        ui.atur_tabel(self.tv, [("nama", "Sheet", 260, "w"), ("tabel", "Tabel RAB", 210, "w"),
                                ("item", "Baris Volume", 100, "e")], stretch_kol=("nama",), baris_tinggi=30)
        self.tv.cellDoubleClicked.connect(lambda *_: self._ok())
        self.tv.currentCellChanged.connect(lambda *_: self._kelompok())
        lay.addWidget(self.tv, 1)

        n_sembunyi = sum(not d["terlihat"] for d in daftar)
        self.cb_semua = QCheckBox(f"Tampilkan sheet tersembunyi ({n_sembunyi})")
        self.cb_semua.setChecked(any(not d["terlihat"] and d["nama"] == terakhir for d in daftar))
        self.cb_semua.toggled.connect(self._isi)
        if n_sembunyi:
            lay.addWidget(self.cb_semua)
        else:
            self.cb_semua.setVisible(False)

        self.g_kel = ui.Kartu(lembut=True)
        self.l_kel = QVBoxLayout(self.g_kel)
        self.l_kel.setContentsMargins(14, 10, 14, 10)
        self.l_kel.setSpacing(4)
        self.g_kel.setVisible(False)
        lay.addWidget(self.g_kel)
        self._grup_kel = QButtonGroup(self)

        bb = QHBoxLayout()
        bb.addStretch(1)
        bb.addWidget(ui.buat_tombol("Batal", self.reject))
        bb.addWidget(ui.buat_tombol("Pakai Sheet Ini", self._ok, gaya="aksi"))
        lay.addLayout(bb)

        self._baris_nama = []
        self._isi()
        self._kelompok()

    def _isi(self):
        r_now = self.tv.currentRow()
        lama = self._baris_nama[r_now] if 0 <= r_now < len(self._baris_nama) else self.terakhir
        self.tv.blockSignals(True)
        self.tv.setRowCount(0)
        self._baris_nama = []
        pilih = 0
        for d in self.daftar:
            if not d["terlihat"] and not self.cb_semua.isChecked():
                continue
            r = self.tv.rowCount()
            self.tv.insertRow(r)
            self._baris_nama.append(d["nama"])
            ket = ("✓ terdeteksi" if d["tabel"] else "—") + ("" if d["terlihat"] else "  (tersembunyi)")
            bg = "#E2EFDA" if d["saran"] and not ui.apakah_gelap() else ("#1E4D30" if d["saran"] else None)
            fg = ui.warna("REDUP") if not d["tabel"] else None
            self.tv.setItem(r, 0, ui.item_tabel(d["nama"], "w", warna_fg=fg, warna_bg=bg, tebal=bool(d["saran"])))
            self.tv.setItem(r, 1, ui.item_tabel(ket, "w", warna_fg=fg, warna_bg=bg))
            self.tv.setItem(r, 2, ui.item_tabel(str(d["item"] or ""), "e", warna_fg=fg, warna_bg=bg))
            if d["nama"] == lama or (pilih == 0 and d["saran"]):
                pilih = r
        self.tv.blockSignals(False)
        if self._baris_nama:
            self.tv.selectRow(pilih)
        self._kelompok()

    def _kelompok(self):
        while self.l_kel.count():
            it = self.l_kel.takeAt(0)
            if it.widget():
                it.widget().deleteLater()
        for b in list(self._grup_kel.buttons()):
            self._grup_kel.removeButton(b)

        r = self.tv.currentRow()
        nama = self._baris_nama[r] if 0 <= r < len(self._baris_nama) else ""
        kel = next((d.get("kelompok") or [] for d in self.daftar if d["nama"] == nama), [])
        if len(kel) < 2:
            self.g_kel.setVisible(False)
            self._idx_kel = -1
            return

        hdr = QLabel("Kolom harga yang dipakai (sebelum pajak):")
        hdr.setStyleSheet("font-size: 12px; font-weight: 600;")
        self.l_kel.addWidget(hdr)
        for i, g in enumerate(kel):
            pj = f", PPN {g['tarif'] * 100:g}% per item" if g.get("tarif") else ""
            rb = QRadioButton(f"{g['nama']}  —  total sebelum pajak Rp {g['total']:,.0f}{pj}")
            self._grup_kel.addButton(rb, i)
            self.l_kel.addWidget(rb)
            if i == len(kel) - 1:
                rb.setChecked(True)
        self.g_kel.setVisible(True)

    def _ok(self):
        r = self.tv.currentRow()
        if not (0 <= r < len(self._baris_nama)):
            ui.info(self, "Pilih Sheet", "Pilih salah satu sheet.")
            return
        self.hasil = self._baris_nama[r]
        cid = self._grup_kel.checkedId()
        self.kelompok = cid if cid >= 0 else None
        self.accept()


class JendelaLengkap(QDialog):
    """Buat MC-0, Laporan Fisik, atau Laporan Lengkap (berantai) dari 1 file RAB."""

    FORM = (
        ("Data Kontrak", (("kegiatan", "Kegiatan"), ("subkegiatan", "Sub kegiatan"), ("pekerjaan", "Pekerjaan"),
                          ("lokasi", "Lokasi"), ("nospk", "No. SPK"), ("tglspk", "Tanggal SPK"),
                          ("nilaispk", "Nilai SPK (Rp)"), ("nospmk", "No. SPMK"), ("tglspmk", "Tanggal SPMK"),
                          ("waktu", "Waktu pelaksanaan (hari)"), ("tahun", "Tahun anggaran"), ("pagu", "Pagu (Rp)"))),
        ("Penyedia & Pengawas", (("kontraktor", "Kontraktor"), ("dirkontraktor", "Direktur kontraktor"),
                                 ("pelaksana", "Pelaksana"), ("k3", "Petugas K3"),
                                 ("konsultan", "Konsultan pengawas"), ("dirkonsultan", "Direktur konsultan"),
                                 ("teamleader", "Team leader"), ("inspector", "Inspector"))),
        ("Pejabat & Kop OPD", (("ppk", "PPK"), ("nipppk", "NIP PPK"), ("pptk", "PPTK"), ("nippptk", "NIP PPTK"),
                               ("opd1", "Jabatan OPD baris 1"), ("opd2", "Jabatan OPD baris 2"),
                               ("opd3", "Jabatan OPD baris 3"), ("pemda", "Kop: pemerintah"),
                               ("dinas1", "Kop: dinas baris 1"), ("dinas2", "Kop: dinas baris 2"),
                               ("alamat", "Kop: alamat"))),
    )
    BAGIAN_MC0 = ("database", "cover", "rab", "mc0")
    LANGKAH = (
        ("mc0", "MC-0", "Database, COVER, RAB, MC-0 dari RAB (wajib, dasar semua laporan)"),
        ("kurva", "Kurva S", "Time schedule & kurva S, jadwal otomatis per tahap kerja"),
        ("mingguan", "Laporan Mingguan", "1 blok per minggu + sampul tiap minggu"),
        ("bulanan", "Laporan Bulanan", "Rekap tiap 4 minggu + sampul tiap bulan"),
        ("harian", "Laporan Harian", "Volume minggu dibagi ke hari kerja (tanpa sampul)"),
        ("cco", "CCO / Addendum", "Dari RAB addendum; lalu TS Add & Mingguan Add otomatis"),
        ("realpel", "Realisasi Pelaksanaan", "Kurva S rencana vs realisasi dari Laporan Mingguan"),
        ("mc100", "MC-100", "Realisasi s/d minggu terakhir"),
    )
    BUTUH = {"kurva": ("mc0",), "mingguan": ("kurva",), "bulanan": ("mingguan",), "harian": ("mingguan",),
             "cco": ("mc0",), "mc100": ("mingguan",), "realpel": ("mingguan",)}
    LABEL_STATUS = {"analisa": "ada", "ahsp": "AHSP bawaan", "tanpa": "BELUM ADA", "rusak": "RUSAK"}

    _sig_daftar = Signal(object, str)
    _sig_rab = Signal(object, str, str)

    def __init__(self, app, folder_awal="", mode="lengkap"):
        super().__init__(app)
        import laporan_lengkap as ll
        self.app, self.ll, self.mode = app, ll, mode
        self.rab = None
        self.sheet_rab, self.kelompok = "", None
        self.ubah = {}
        c = _cfg_f(app).get("lengkap", {})
        ui.pasang_ikon(self)
        self.setWindowTitle({"mc0": "Buat MC-0 (dari RAB)", "semua": "Buat Laporan Lengkap"}.get(mode, "Laporan Fisik Lengkap"))
        self.resize(1060, 740)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(18, 16, 18, 16)
        lay.setSpacing(10)

        self.nb = ui.NotebookSegmen()
        lay.addWidget(self.nb, 1)

        t1, t2, t3_luar = QWidget(), QWidget(), QWidget()
        for w in (t1, t2, t3_luar):
            w.setObjectName("transparan")
        self.nb.add(t1, "1. File & Scan RAB")
        self.nb.add(t2, "2. Data Kontrak")
        self.nb.add(t3_luar, "3. Laporan & Generate" if mode == "semua" else "3. Bagian & Generate")

        self._bangun_tab1(t1, c)
        self._bangun_tab2(t2, c)
        self._bangun_tab3(t3_luar, c, folder_awal)

        self._sig_daftar.connect(self._on_daftar_sheet)
        self._sig_rab.connect(self._on_scan_sheet)
        self.e_rab.textChanged.connect(lambda *_: self._file_berubah())

    def _bangun_tab1(self, t1, c):
        lay = QVBoxLayout(t1)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(10)

        g = ui.Kartu()
        gl = QGridLayout(g)
        gl.setContentsMargins(16, 14, 16, 14)
        gl.setSpacing(8)
        self.e_rab = QLineEdit(c.get("rab", ""))
        self.e_ana = QLineEdit(c.get("analisa", ""))
        for r, (lb, ed, ket) in enumerate((
            ("File RAB", self.e_rab, "RAB kontraktor (boleh berisi sheet REKAP ANALISA & analisa)"),
            ("File analisa (opsional)", self.e_ana, "RAB perencanaan / AHSP Cipta Karya; kosong = AHSP SE 30/2025 bawaan"),
        )):
            lbl = QLabel(lb)
            lbl.setStyleSheet("font-weight: 600;")
            gl.addWidget(lbl, r * 2, 0)
            gl.addWidget(ed, r * 2, 1)
            gl.addWidget(ui.buat_tombol("Pilih…", lambda _=False, e=ed: self._pilih(e)), r * 2, 2)
            k_lbl = QLabel(ket)
            k_lbl.setObjectName("kecil")
            gl.addWidget(k_lbl, r * 2 + 1, 1, 1, 2)
        gl.setColumnStretch(1, 1)
        lay.addWidget(g)

        bb = QHBoxLayout()
        self.b_scan = ui.buat_tombol("Scan RAB", self.scan, gaya="aksi")
        self.l_scan = QLabel("Pilih file RAB lalu klik Scan RAB. Klik 2× baris hasil scan untuk mengoreksi sebelum generate.")
        self.l_scan.setObjectName("sub")
        self.l_scan.setWordWrap(True)
        bb.addWidget(self.b_scan)
        bb.addSpacing(8)
        bb.addWidget(self.l_scan, 1)
        lay.addLayout(bb)

        self.tv = QTableWidget()
        ui.atur_tabel(self.tv, [
            ("no", "No", 60, "w"), ("uraian", "Uraian Pekerjaan", 320, "w"), ("sat", "Sat", 55, "center"),
            ("vol", "Volume", 80, "e"), ("harga", "Harga Satuan", 105, "e"), ("status", "Analisa", 95, "w"),
            ("ket", "Keterangan", 230, "w"),
        ], stretch_kol=("uraian",), baris_tinggi=28)
        self.tv.cellDoubleClicked.connect(lambda *_: self._ubah_baris())
        lay.addWidget(self.tv, 1)

    def _bangun_tab2(self, t2, c):
        lay = QVBoxLayout(t2)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(10)

        fdk = ui.Kartu()
        fl = QHBoxLayout(fdk)
        fl.setContentsMargins(16, 12, 16, 12)
        fl.setSpacing(8)
        lbl = QLabel("File data kontrak (opsional)")
        lbl.setStyleSheet("font-weight: 600;")
        self.e_dk = QLineEdit(c.get("file_kontrak", ""))
        fl.addWidget(lbl)
        fl.addWidget(self.e_dk, 1)
        fl.addWidget(ui.buat_tombol("Pilih & Muat…", self._pilih_kontrak, gaya="lembut"))
        lay.addWidget(fdk)

        sc = QScrollArea()
        sc.setWidgetResizable(True)
        sc.setFrameShape(QFrame.Shape.NoFrame)
        sc.viewport().setObjectName("transparan")
        wadah = QWidget()
        wadah.setObjectName("transparan")
        wl = QGridLayout(wadah)
        wl.setContentsMargins(0, 0, 4, 0)
        wl.setSpacing(10)

        self.ed_k = {}
        simpan = c.get("data", {})
        for j, (judul, isian) in enumerate(self.FORM):
            g = ui.Grup(judul)
            for key, lb in isian:
                l = QLabel(lb)
                l.setObjectName("kecil")
                ed = QLineEdit(str(simpan.get(key, "") or ""))
                self.ed_k[key] = ed
                g.lay_isi.addWidget(l)
                g.lay_isi.addWidget(ed)
            g.lay_isi.addStretch(1)
            wl.addWidget(g, 0, j)
            wl.setColumnStretch(j, 1)

        g_kop = ui.Grup("Kop untuk COVER (gambar dari PC)",
                        catatan="Kop kosong = memakai nama dari data kontrak. Kegiatan/pekerjaan/lokasi terisi otomatis dari kop RAB saat Scan.")
        self.ed_kop = {}
        for key, lb, _ in KOP:
            r = QHBoxLayout()
            l = QLabel(lb)
            l.setFixedWidth(130)
            ed = QLineEdit(c.get(key, ""))
            self.ed_kop[key] = ed
            r.addWidget(l)
            r.addWidget(ed, 1)
            r.addWidget(ui.buat_tombol("Pilih…", lambda _=False, e=ed: self._pilih(e, gambar=True), gaya="lembut"))
            r.addWidget(ui.buat_tombol("Hapus", lambda _=False, e=ed: e.setText(""), gaya="bahaya"))
            g_kop.lay_isi.addLayout(r)
        wl.addWidget(g_kop, 1, 0, 1, 3)

        sc.setWidget(wadah)
        lay.addWidget(sc, 1)

    def _bangun_tab3(self, t3_luar, c, folder_awal):
        lay = QVBoxLayout(t3_luar)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(10)

        sc = QScrollArea()
        sc.setWidgetResizable(True)
        sc.setFrameShape(QFrame.Shape.NoFrame)
        sc.viewport().setObjectName("transparan")
        wadah = QWidget()
        wadah.setObjectName("transparan")
        wl = QVBoxLayout(wadah)
        wl.setContentsMargins(0, 0, 4, 0)
        wl.setSpacing(12)

        if self.mode == "semua":
            self._tab3_semua(wl, c, folder_awal)
            sc.setWidget(wadah)
            lay.addWidget(sc, 1)
            bb = QHBoxLayout()
            bb.addStretch(1)
            bb.addWidget(ui.buat_tombol("Buat Laporan Lengkap  ▶", self.generate_semua, gaya="aksi"))
            lay.addLayout(bb)
            return

        self.cb_bag = {}
        g = ui.Grup("Bagian yang Dibuat")
        if self.mode == "mc0":
            for key in self.BAGIAN_MC0:
                cb = QCheckBox(key.upper())
                cb.setChecked(True)
                self.cb_bag[key] = cb
            g.lay_isi.addWidget(QLabel("Dibuat otomatis: Database, COVER (sampul MC-0), RAB, dan MC-0."))
        else:
            pilih_lama = set(c.get("bagian", [k_ for k_, _, _, a in self.ll.BAGIAN if a]))
            grid = QGridLayout()
            for i, (key, lb, _, aktif) in enumerate(self.ll.BAGIAN):
                cb = QCheckBox(lb + ("" if aktif else "  (tahap 2)"))
                cb.setChecked(aktif and (key in pilih_lama or key in self.ll.WAJIB))
                cb.setEnabled(aktif and key not in self.ll.WAJIB)
                self.cb_bag[key] = cb
                grid.addWidget(cb, i // 2, i % 2)
            g.lay_isi.addLayout(grid)
        self.cb_kuning = QCheckBox("Tandai KUNING item tanpa analisa di sheet RAB hasil")
        self.cb_kuning.setChecked(c.get("kuning", True))
        g.lay_isi.addWidget(self.cb_kuning)
        wl.addWidget(g)

        gs = ui.Grup("Simpan Hasil",
                     catatan="Hasil: '<MC0 / Laporan Fisik> <nama folder hasil>.xlsx'. Diisi lewat Excel/LibreOffice agar rumus & grafik tetap utuh.")
        self.rb_baru = QRadioButton("File baru (di folder di bawah)")
        self.rb_sama = QRadioButton("Tambahkan ke file RAB yang dipilih (dicadangkan dulu ke _cadangan)")
        (self.rb_sama if c.get("simpan", "baru") == "sama" else self.rb_baru).setChecked(True)
        gs.lay_isi.addWidget(self.rb_baru)
        gs.lay_isi.addWidget(self.rb_sama)
        ro = QHBoxLayout()
        ro.addWidget(QLabel("Folder file baru"))
        self.e_out = QLineEdit(c.get("output", folder_awal))
        ro.addWidget(self.e_out, 1)
        ro.addWidget(ui.buat_tombol("Pilih…", self._pilih_out))
        gs.lay_isi.addLayout(ro)
        wl.addWidget(gs)
        wl.addStretch(1)

        sc.setWidget(wadah)
        lay.addWidget(sc, 1)
        bb = QHBoxLayout()
        bb.addStretch(1)
        bb.addWidget(ui.buat_tombol("Generate  ▶", self.generate, gaya="aksi"))
        lay.addLayout(bb)

    def _tab3_semua(self, wl, c, folder_awal):
        cs = _cfg_f(self.app).get("laporan_lengkap", {})
        g1 = ui.Grup("Laporan yang Dibuat (Berurutan ke Satu File)")
        pilih_lama = set(cs.get("langkah", ["mc0", "kurva", "mingguan", "bulanan"]))
        self.cb_langkah = {}
        for key, judul, ket in self.LANGKAH:
            row = QHBoxLayout()
            cb = QCheckBox(judul)
            cb.setFixedWidth(185)
            cb.setChecked(key == "mc0" or key in pilih_lama)
            if key == "mc0":
                cb.setEnabled(False)
            cb.toggled.connect(lambda _c, k_=key: self._langkah_berubah(k_))
            self.cb_langkah[key] = cb
            lk = QLabel(ket)
            lk.setObjectName("kecil")
            row.addWidget(cb)
            row.addWidget(lk, 1)
            g1.lay_isi.addLayout(row)
        wl.addWidget(g1)

        gp = ui.Grup("Pilihan Tiap Laporan")
        gr = QGridLayout()
        gr.setSpacing(8)
        self.sp_pel = QSpinBox()
        self.sp_pel.setRange(0, 720)
        self.sp_pel.setSingleStep(30)
        self.sp_pel.setValue(self._angka(cs.get("pemeliharaan", 180), 180))
        gr.addWidget(QLabel("Kurva S: masa pemeliharaan (hari)"), 0, 0)
        gr.addWidget(self.sp_pel, 0, 1, Qt.AlignmentFlag.AlignLeft)

        gr.addWidget(QLabel("Mingguan: isi 'dalam minggu ini'"), 1, 0)
        self.rb_mg_draf = QRadioButton("Draf dari rencana kurva S")
        self.rb_mg_kosong = QRadioButton("Kosong (diisi manual)")
        (self.rb_mg_kosong if cs.get("isi_mingguan") == "kosong" else self.rb_mg_draf).setChecked(True)
        rmg = QHBoxLayout()
        rmg.addWidget(self.rb_mg_draf)
        rmg.addWidget(self.rb_mg_kosong)
        rmg.addStretch(1)
        gr.addLayout(rmg, 1, 1, 1, 2)

        self.cb_mg_mg = QComboBox()
        self.cb_mg_mg.setEditable(True)
        self.cb_mg_mg.addItems(["semua", "terakhir"])
        self.cb_mg_mg.setCurrentText(cs.get("minggu_mingguan", "semua"))

        self.cb_bl_bl = QComboBox()
        self.cb_bl_bl.setEditable(True)
        self.cb_bl_bl.addItems(["semua", "terakhir"])
        self.cb_bl_bl.setCurrentText(cs.get("bulan_bulanan", "semua"))

        self.cb_mg_har = QComboBox()
        self.cb_mg_har.setEditable(True)
        self.cb_mg_har.addItems(["terakhir", "semua"])
        self.cb_mg_har.setCurrentText(cs.get("minggu_harian", "terakhir"))

        for r, (lb, cb, ket) in enumerate((
            ("Mingguan: minggu ke-", self.cb_mg_mg, "Sampul & area cetak hanya periode ini"),
            ("Bulanan: bulan ke-", self.cb_bl_bl, "Sheet & sampul hanya bulan ini"),
            ("Harian: minggu ke-", self.cb_mg_har, "Mis. terakhir · semua · 3 · 1-4"),
        ), 2):
            gr.addWidget(QLabel(lb), r, 0)
            gr.addWidget(cb, r, 1)
            lk = QLabel(ket)
            lk.setObjectName("kecil")
            gr.addWidget(lk, r, 2)

        self.e_add = QLineEdit(cs.get("addendum", ""))
        gr.addWidget(QLabel("CCO: file RAB addendum"), 5, 0)
        gr.addWidget(self.e_add, 5, 1, 1, 2)
        gr.addWidget(ui.buat_tombol("Pilih…", lambda: self._pilih(self.e_add)), 5, 3)

        self.e_sheet_add = QLineEdit(cs.get("sheet_add", ""))
        self.e_mulai_add = QLineEdit(cs.get("mulai_add", ""))
        self.e_ke_add = QLineEdit(cs.get("ke_add", "I"))
        fa = QHBoxLayout()
        for t, w, wd in (("Sheet", self.e_sheet_add, 110), ("Tgl mulai (dd/mm/yyyy)", self.e_mulai_add, 110),
                         ("Addendum ke-", self.e_ke_add, 60)):
            fa.addWidget(QLabel(t))
            w.setFixedWidth(wd)
            fa.addWidget(w)
        fa.addStretch(1)
        gr.addLayout(fa, 6, 1, 1, 3)
        gr.setColumnStretch(2, 1)
        gp.lay_isi.addLayout(gr)
        wl.addWidget(gp)

        gs = ui.Grup("Simpan Hasil",
                     catatan="Hasil: 'Laporan Fisik <nama folder hasil>.xlsx'. Bila satu langkah gagal, langkah sebelumnya tetap tersimpan.")
        self.cb_kuning = QCheckBox("Tandai KUNING item tanpa analisa di sheet RAB hasil")
        self.cb_kuning.setChecked(c.get("kuning", True))
        gs.lay_isi.addWidget(self.cb_kuning)
        ro = QHBoxLayout()
        ro.addWidget(QLabel("Folder hasil"))
        self.e_out = QLineEdit(cs.get("output") or c.get("output", folder_awal))
        ro.addWidget(self.e_out, 1)
        ro.addWidget(ui.buat_tombol("Pilih…", self._pilih_out))
        gs.lay_isi.addLayout(ro)
        wl.addWidget(gs)

    def _langkah_berubah(self, key):
        cek = self.cb_langkah[key].isChecked()
        if cek:
            for b in self.BUTUH.get(key, ()):
                if not self.cb_langkah[b].isChecked():
                    self.cb_langkah[b].setChecked(True)
                    self._langkah_berubah(b)
        else:
            for k_, butuh in self.BUTUH.items():
                if key in butuh and self.cb_langkah[k_].isChecked():
                    self.cb_langkah[k_].setChecked(False)
                    self._langkah_berubah(k_)

    @staticmethod
    def _angka(v, cadangan):
        try:
            return int(float(str(v).strip()))
        except ValueError:
            return cadangan

    def _pilih(self, ed, gambar=False):
        ft = "Gambar (*.png *.jpg *.jpeg)" if gambar else "Excel (*.xlsx *.xlsm)"
        p, _ = QFileDialog.getOpenFileName(self, "Pilih file", "", ft)
        if p:
            ed.setText(os.path.normpath(p))

    def _pilih_out(self):
        p = QFileDialog.getExistingDirectory(self, "Pilih folder hasil")
        if p:
            self.e_out.setText(os.path.normpath(p))

    def _pilih_kontrak(self):
        p, _ = QFileDialog.getOpenFileName(self, "Pilih file Excel data kontrak", "", "Excel (*.xlsx *.xlsm);;Semua (*.*)")
        if not p:
            return
        p = os.path.normpath(p)
        self.e_dk.setText(p)
        try:
            data = self.ll.baca_data_kontrak(p)
        except Exception as e:  # noqa: BLE001
            ui.galat(self, self.windowTitle(), f"Tidak bisa membaca data kontrak:\n{e}")
            return
        n = 0
        for key, ed in self.ed_k.items():
            if key in data and data[key] not in (None, ""):
                ed.setText(self.ll.teks_kontrak(key, data[key]))
                n += 1
        if n:
            ui.info(self, self.windowTitle(), f"{n} isian data kontrak terisi dari file itu.")
        else:
            ui.peringatan(self, self.windowTitle(), "Tidak ada isian data kontrak yang dikenali di file itu.")

    def _file_berubah(self):
        self.rab, self.sheet_rab = None, ""
        self.tv.setRowCount(0)
        self.l_scan.setText("Klik Scan RAB: sheet di file dibaca, lalu pilih sheet RAB yang dipakai.")

    def scan(self):
        path = self.e_rab.text().strip()
        if not os.path.exists(path):
            ui.galat(self, "RAB", "Pilih file RAB dulu.")
            return
        self.b_scan.setEnabled(False)
        self.l_scan.setText("Memeriksa sheet di file…")

        def kerja():
            try:
                import baca_rab as br
                self._sig_daftar.emit(br.daftar_sheet(path)[1], "")
            except BaseException as e:  # noqa: BLE001
                self._sig_daftar.emit(None, str(e))
        threading.Thread(target=kerja, daemon=True).start()

    def _on_daftar_sheet(self, daftar, err):
        self.b_scan.setEnabled(True)
        if err:
            self.l_scan.setText("Gagal membaca file.")
            ui.galat(self, "Scan RAB", err)
            return
        path = self.e_rab.text().strip()
        dlg = PilihSheet(self, os.path.basename(path), daftar, self.sheet_rab)
        if dlg.exec() != QDialog.DialogCode.Accepted or not dlg.hasil:
            self.l_scan.setText("Scan dibatalkan: sheet RAB belum dipilih.")
            return
        self.kelompok = dlg.kelompok
        self._scan_sheet(path, dlg.hasil)

    def _scan_sheet(self, path, sheet):
        self.b_scan.setEnabled(False)
        self.l_scan.setText(f"Membaca sheet '{sheet}'…")

        def kerja():
            try:
                import baca_rab as br
                import ahsp_ck as ck
                rab = br.baca(path, sheet=sheet, kelompok=self.kelompok, ikut_sembunyi=True)
                if not rab["ada_sheet_analisa"]:
                    ana = self.e_ana.text().strip()
                    data = ck.muat(ana) if ana and os.path.exists(ana) else ck.muat(
                        os.path.join(self.app.skill_dir, "template", "ahsp_ck_2025.json"))
                    rab = br.baca(path, data, sheet=sheet, kelompok=self.kelompok, ikut_sembunyi=True)
                ana = self.e_ana.text().strip()
                if ana and os.path.exists(ana):
                    import analisa_sheet as an
                    an.hubungkan_perencanaan(rab, ana, log=lambda *_: None)
                self._sig_rab.emit(rab, sheet, "")
            except BaseException as e:  # noqa: BLE001
                self._sig_rab.emit(None, sheet, str(e))
        threading.Thread(target=kerja, daemon=True).start()

    def _on_scan_sheet(self, rab, sheet, err):
        self.b_scan.setEnabled(True)
        if err:
            self.l_scan.setText("Gagal membaca RAB.")
            ui.galat(self, "Scan RAB", err)
            return
        self.sheet_rab = sheet
        self._tampil(rab)

    def _nilai_baris(self, b):
        return (
            b["no"],
            ("    - " if b["jenis"] == "subitem" else "") + b["uraian"],
            b["sat"],
            "" if b["vol"] is None else f"{b['vol']:,.2f}",
            "" if b["harga"] is None else f"{b['harga']:,.2f}",
            self.LABEL_STATUS.get(b["status"], ""),
            b["ket"],
        )

    def _isi_baris_tv(self, row, b):
        import baca_rab as br
        bg = None
        tebal = b["jenis"] in ("grup", "subgrup")
        if b.get("r") in self.ubah:
            bg = "#1E3A5F" if ui.apakah_gelap() else "#DDEBF7"
        elif br.perlu_peringatan(b):
            bg = "#5C4813" if ui.apakah_gelap() else "#FFF2CC"
        vals = self._nilai_baris(b)
        ancs = ("w", "w", "center", "e", "e", "w", "w")
        for c, (val, anc) in enumerate(zip(vals, ancs)):
            self.tv.setItem(row, c, ui.item_tabel(val, anc, warna_bg=bg, tebal=tebal))

    def _tampil(self, rab):
        import baca_rab as br
        self.rab = rab
        self.ubah = {}
        self.tv.setRowCount(len(rab["baris"]))
        for i, b in enumerate(rab["baris"]):
            self._isi_baris_tv(i, b)
        n, hit, kuning = br.ringkas(rab)
        n_hide = sum(1 for b in rab["baris"] if b.get("sembunyi"))
        self.l_scan.setText(
            f"Sheet '{rab['sheet']}': {n} item — "
            + ", ".join(f"{self.LABEL_STATUS.get(k, k)} {v}" for k, v in sorted(hit.items()))
            + f"; KUNING {len(kuning)} item"
            + (f"; {n_hide} baris di-hide ikut" if n_hide else "")
        )
        for key in ("kegiatan", "subkegiatan", "pekerjaan", "lokasi", "tahun", "kontraktor"):
            if rab["info"].get(key) and not self.ed_k[key].text().strip():
                self.ed_k[key].setText(str(rab["info"][key]))
        if kuning:
            ui.peringatan(self, "Scan RAB",
                          f"{len(kuning)} item belum punya analisa / rujukan analisa rusak / jumlah harga tidak sesuai "
                          "(baris KUNING). Generate tetap bisa dilanjutkan.")

    def _ubah_baris(self):
        r = self.tv.currentRow()
        if not (self.rab and 0 <= r < len(self.rab["baris"])):
            return
        b = self.rab["baris"][r]
        if not b.get("r"):
            return
        item = b["jenis"] in ("item", "subitem")
        d = QDialog(self)
        ui.pasang_ikon(d)
        d.setWindowTitle("Ubah Baris RAB")
        d.resize(560, 290 if item else 180)
        lay = QVBoxLayout(d)
        lay.setContentsMargins(18, 16, 18, 16)
        lay.setSpacing(10)
        info_l = QLabel(f"Baris {b['r']} di sheet '{self.rab['sheet']}' ({b['jenis']})")
        info_l.setObjectName("kecil")
        lay.addWidget(info_l)
        isian = [("no", "No", b["no"]), ("uraian", "Uraian pekerjaan", b["uraian"])]
        if item:
            isian += [("sat", "Satuan", b["sat"]),
                      ("vol", "Volume", "" if b["vol"] is None else f"{b['vol']:.10g}"),
                      ("harga", "Harga satuan", "" if b["harga"] is None else f"{b['harga']:.10g}")]
        grid = QGridLayout()
        eds = {}
        for j, (k_, lb, nilai) in enumerate(isian):
            grid.addWidget(QLabel(lb), j, 0)
            ed = QLineEdit(str(nilai or ""))
            eds[k_] = ed
            grid.addWidget(ed, j, 1)
        grid.setColumnStretch(1, 1)
        lay.addLayout(grid)

        def angka(t):
            t = t.strip().replace(" ", "")
            if not t:
                return None
            if "," in t and "." in t:
                t = t.replace(".", "").replace(",", ".") if t.rfind(",") > t.rfind(".") else t.replace(",", "")
            elif "," in t:
                t = t.replace(",", ".")
            return float(t)

        def simpan():
            baru = {"no": eds["no"].text().strip(), "uraian": " ".join(eds["uraian"].text().split())}
            if item:
                try:
                    baru.update(sat=eds["sat"].text().strip(), vol=angka(eds["vol"].text()), harga=angka(eds["harga"].text()))
                except ValueError:
                    ui.galat(d, "Ubah Baris RAB", "Volume / harga satuan harus angka.")
                    return
            if not baru["uraian"]:
                ui.galat(d, "Ubah Baris RAB", "Uraian tidak boleh kosong.")
                return
            b.update(baru)
            if item and b.get("vol") is not None and b.get("harga") is not None:
                b["jumlah"] = b["vol"] * b["harga"]
            self.ubah[b["r"]] = dict(self.ubah.get(b["r"], {}), **baru)
            self._isi_baris_tv(r, b)
            d.accept()

        bb = QHBoxLayout()
        bb.addStretch(1)
        bb.addWidget(ui.buat_tombol("Batal", d.reject))
        bb.addWidget(ui.buat_tombol("Simpan", simpan, gaya="aksi"))
        lay.addLayout(bb)
        d.exec()

    def _file_ubah(self):
        if not self.ubah:
            return ""
        os.makedirs(self.app.data_app, exist_ok=True)
        p = os.path.join(self.app.data_app, "rab_diubah.json")
        with open(p, "w", encoding="utf-8") as f_:
            json.dump({str(r): x for r, x in self.ubah.items()}, f_, ensure_ascii=False, indent=1)
        return p

    def generate_semua(self):
        import jadwal as jd
        if not self.rab:
            ui.galat(self, self.windowTitle(), "Scan RAB dulu (tab 1).")
            return
        langkah = [k_ for k_, _, _ in self.LANGKAH if self.cb_langkah[k_].isChecked()]
        for cb in (self.cb_mg_mg, self.cb_bl_bl, self.cb_mg_har):
            try:
                bl.pilih_periode(cb.currentText().strip() or "semua", range(1, 60))
            except SystemExit as e:
                ui.galat(self, self.windowTitle(), str(e))
                return
        cco = {}
        if "cco" in langkah:
            mulai = jd.ke_tanggal(self.e_mulai_add.text().strip())
            if not (self.e_add.text().strip() and os.path.exists(self.e_add.text().strip()) and mulai):
                ui.galat(self, self.windowTitle(), "CCO: pilih file RAB addendum dan isi tanggal mulai addendum (dd/mm/yyyy).")
                return
            cco = {"addendum": self.e_add.text().strip(), "sheet_add": self.e_sheet_add.text().strip(),
                   "mulai": mulai.isoformat(), "ke": self.e_ke_add.text().strip() or "I"}
        out = self.e_out.text().strip() or os.path.dirname(self.e_rab.text().strip())
        data = {k: ed.text().strip() for k, ed in self.ed_k.items()}
        cf = _cfg_f(self.app)
        nama_pr = cf.get("nama") or ""
        dasar = f"Laporan Fisik {nama_pr}" if (nama_pr and not self.e_out.text().strip()) else bl.nama_hasil(
            "MC0" if langkah == ["mc0"] else "Laporan Fisik", out, "")
        hasil = cf.get("file_kerja") if (cf.get("file_kerja") and os.path.isfile(cf.get("file_kerja"))
                                          and "mc0" not in langkah) else os.path.join(
            out, (bl.nama_hasil("MC0" if langkah == ["mc0"] else "Laporan Fisik", out) if not nama_pr
                  else f"{'MC0' if langkah == ['mc0'] else 'Laporan Fisik'} {nama_pr}.xlsx"))
        if os.path.exists(hasil) and not ui.tanya_ya_tidak(
                self, self.windowTitle(), f"File sudah ada:\n{hasil}\n\nTimpa (dibuat ulang dari awal)?"):
            return
        os.makedirs(self.app.data_app, exist_ok=True)
        pj = os.path.join(self.app.data_app, "data_lengkap.json")
        with open(pj, "w", encoding="utf-8") as f_:
            json.dump(data, f_, ensure_ascii=False, indent=1)
        kop = {k_: ed.text().strip() for k_, ed in self.ed_kop.items()}
        libur = cf.get("libur", [])
        isi_mg = "kosong" if self.rb_mg_kosong.isChecked() else "draf"
        rencana = {
            "output": hasil, "rab": self.e_rab.text().strip(), "sheet": self.rab["sheet"],
            "kelompok": self.kelompok + 1 if self.kelompok is not None else 0,
            "analisa": self.e_ana.text().strip(), "data": pj, "kop": arg_logo(self.app, kop),
            "ubah": self._file_ubah(),
            "tanpa_kuning": not self.cb_kuning.isChecked(), "langkah": langkah,
            "pemeliharaan": self.sp_pel.value(), "isi_mingguan": isi_mg,
            "minggu_mingguan": self.cb_mg_mg.currentText().strip() or "semua",
            "bulan_bulanan": self.cb_bl_bl.currentText().strip() or "semua",
            "cco": cco,
            "harian": {"minggu": self.cb_mg_har.currentText().strip() or "terakhir",
                       "libur": "; ".join(f"{iso}={ket}" if ket else iso for iso, ket in libur),
                       "ahsp": self.e_ana.text().strip() or cf.get("generate", {}).get("ahsp", ""),
                       "pdf": False},
        }
        pr = os.path.join(self.app.data_app, "rencana_lengkap.json")
        with open(pr, "w", encoding="utf-8") as f_:
            json.dump(rencana, f_, ensure_ascii=False, indent=1)
        cf["lengkap"] = dict(cf.get("lengkap", {}), rab=self.e_rab.text().strip(),
                             analisa=self.e_ana.text().strip(), data=data,
                             kuning=self.cb_kuning.isChecked(), file_kontrak=self.e_dk.text().strip(), **kop)
        cf["laporan_lengkap"] = {
            "langkah": langkah, "pemeliharaan": str(self.sp_pel.value()), "isi_mingguan": isi_mg,
            "minggu_harian": self.cb_mg_har.currentText().strip(), "addendum": self.e_add.text().strip(),
            "minggu_mingguan": self.cb_mg_mg.currentText().strip(),
            "bulan_bulanan": self.cb_bl_bl.currentText().strip(),
            "sheet_add": self.e_sheet_add.text().strip(), "mulai_add": self.e_mulai_add.text().strip(),
            "ke_add": self.e_ke_add.text().strip(), "output": out,
        }
        cf["file_kerja"] = hasil
        _simpan_f(self.app)
        judul = self.windowTitle()
        self.accept()
        self.app.jalankan([os.path.join(self.app.here, "laporan_berantai.py"), "--rencana", pr], judul, hasil=hasil)

    def generate(self):
        if not self.rab:
            ui.galat(self, "Laporan Lengkap", "Scan RAB dulu (tab 1).")
            return
        out = self.e_out.text().strip() or os.path.dirname(self.e_rab.text().strip())
        data = {k: ed.text().strip() for k, ed in self.ed_k.items()}
        cf = _cfg_f(self.app)
        awalan = "MC0" if self.mode == "mc0" else "Laporan Fisik"
        gabung = self.rb_sama.isChecked()
        nama_pr = cf.get("nama") or ""
        nama_file = f"{awalan} {nama_pr}.xlsx" if nama_pr else bl.nama_hasil(awalan, out)
        hasil = os.path.join(self.app.data_app if gabung else out, nama_file)
        os.makedirs(self.app.data_app, exist_ok=True)
        pj = os.path.join(self.app.data_app, "data_lengkap.json")
        with open(pj, "w", encoding="utf-8") as f_:
            json.dump(data, f_, ensure_ascii=False, indent=1)
        bagian = [k for k, cb in self.cb_bag.items() if cb.isChecked()]
        kop = {k_: ed.text().strip() for k_, ed in self.ed_kop.items()}
        cf["lengkap"] = {
            "rab": self.e_rab.text().strip(), "analisa": self.e_ana.text().strip(),
            "data": data, "bagian": bagian, "kuning": self.cb_kuning.isChecked(), "output": out,
            "simpan": "sama" if gabung else "baru", "file_kontrak": self.e_dk.text().strip(), **kop,
        }
        cf["file_kerja"] = self.e_rab.text().strip() if gabung else hasil
        _simpan_f(self.app)
        a = [os.path.join(self.app.here, "laporan_lengkap.py"), "--rab", self.e_rab.text().strip(),
             "--output", hasil, "--data", pj, "--bagian", ",".join(bagian), "--sheet", self.rab["sheet"]]
        if self.kelompok is not None:
            a += ["--kelompok", str(self.kelompok + 1)]
        if self.e_ana.text().strip():
            a += ["--analisa", self.e_ana.text().strip()]
        if self._file_ubah():
            a += ["--ubah", self._file_ubah()]
        a += arg_logo(self.app, kop)
        if not self.cb_kuning.isChecked():
            a.append("--tanpa-kuning")
        if gabung:
            a += ["--gabung-ke", self.e_rab.text().strip()]
            hasil = self.e_rab.text().strip()
        judul = self.windowTitle()
        self.accept()
        self.app.jalankan(a, judul, hasil=hasil)


class JendelaKurvaS(QDialog):
    """Buat Kurva S dari MC-0 dengan grafik QPainter interaktif."""

    AWALAN_MC0 = ("MC O", "MC-0", "MC 0", "MC0", "MC.0", "MC.O", "MC-O")
    _sig_daftar = Signal(object, str)
    _sig_baca = Signal(object, str, str)

    def __init__(self, app):
        super().__init__(app)
        import jadwal as jd
        self.app, self.jd = app, jd
        self.baris, self.minggu, self.data = [], [], {}
        self.sheet, self.sumber = "", None
        cf = _cfg_f(app)
        c = cf.get("kurva", {})
        file_def, gabung_def = _file_proyek(app, c.get("file", ""), "simpan" in c)
        ui.pasang_ikon(self)
        self.setWindowTitle("Buat Kurva S (dari MC-0)")
        self.resize(1180, 760)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(18, 16, 18, 16)
        lay.setSpacing(10)

        ff = QHBoxLayout()
        ff.addWidget(QLabel("File MC-0"))
        self.e_file = QLineEdit(file_def)
        ff.addWidget(self.e_file, 1)
        ff.addWidget(ui.buat_tombol("Pilih…", self._pilih))
        self.b_scan = ui.buat_tombol("Scan", self.scan, gaya="aksi")
        ff.addWidget(self.b_scan)
        lay.addLayout(ff)

        self.l_info = QLabel("Pilih file Excel berisi sheet MC-0 lalu klik Scan.")
        self.l_info.setObjectName("kecil")
        lay.addWidget(self.l_info)

        fw = ui.Kartu()
        fwl = QHBoxLayout(fw)
        fwl.setContentsMargins(14, 10, 14, 10)
        fwl.setSpacing(10)
        self.e_mulai = QLineEdit(c.get("mulai", ""))
        self.e_mulai.setFixedWidth(110)
        self.e_waktu = QLineEdit(c.get("waktu", ""))
        self.e_waktu.setFixedWidth(70)
        self.e_pel = QLineEdit(c.get("pemeliharaan", "180"))
        self.e_pel.setFixedWidth(70)
        for lb, w in (("Tgl SPK (dd/mm/yyyy)", self.e_mulai), ("Waktu (hari)", self.e_waktu),
                      ("Pemeliharaan (hari)", self.e_pel)):
            fwl.addWidget(QLabel(lb))
            fwl.addWidget(w)
        fwl.addWidget(ui.buat_tombol("Susun Ulang Otomatis", self.susun, gaya="lembut"))
        self.l_minggu = QLabel("")
        self.l_minggu.setObjectName("kecil")
        fwl.addWidget(self.l_minggu, 1)
        lay.addWidget(fw)

        tengah = QHBoxLayout()
        tengah.setSpacing(12)
        self.tv = QTableWidget()
        ui.atur_tabel(self.tv, [
            ("no", "No", 46, "center"), ("uraian", "Uraian Pekerjaan", 320, "w"), ("bobot", "Bobot %", 75, "e"),
            ("tahap", "Tahap", 95, "w"), ("mulai", "Mulai Mg", 72, "center"), ("durasi", "Durasi", 65, "center"),
            ("minggu", "Minggu Ke", 85, "center"),
        ], stretch_kol=("uraian",), pilih="extended", baris_tinggi=28)
        self.tv.itemSelectionChanged.connect(self._pilih_baris)
        tengah.addWidget(self.tv, 1)

        kanan = QWidget()
        kanan.setFixedWidth(390)
        kl = QVBoxLayout(kanan)
        kl.setContentsMargins(0, 0, 0, 0)
        kl.setSpacing(10)

        gk = ui.Grup("Pratinjau Kurva S Rencana")
        self.kurva_w = ui.KurvaWidget(tinggi=240)
        gk.lay_isi.addWidget(self.kurva_w)
        self.l_kum = QLabel("")
        self.l_kum.setObjectName("kecil")
        self.l_kum.setWordWrap(True)
        gk.lay_isi.addWidget(self.l_kum)
        kl.addWidget(gk)

        ge = ui.Grup("Ubah Baris Terpilih",
                     catatan="Bisa pilih banyak baris sekaligus (Ctrl/Shift). Di Excel bobot tetap bisa diedit.")
        gr = QGridLayout()
        self.sp_mulai = QSpinBox()
        self.sp_mulai.setRange(1, 99)
        self.sp_dur = QSpinBox()
        self.sp_dur.setRange(1, 99)
        gr.addWidget(QLabel("Mulai minggu"), 0, 0)
        gr.addWidget(self.sp_mulai, 0, 1)
        gr.addWidget(QLabel("Durasi (mg)"), 0, 2)
        gr.addWidget(self.sp_dur, 0, 3)
        ge.lay_isi.addLayout(gr)
        ge.lay_isi.addWidget(ui.buat_tombol("Terapkan", self._terapkan, gaya="lembut"))
        kl.addWidget(ge)
        kl.addStretch(1)
        tengah.addWidget(kanan)
        lay.addLayout(tengah, 1)

        fs = QHBoxLayout()
        self.rb_baru = QRadioButton("File baru di folder:")
        self.rb_sama = QRadioButton("Tambahkan sheet TS ke file MC-0")
        simpan_sama = (c.get("simpan") == "sama") if "simpan" in c else bool(_cfg_f(app).get("file_kerja"))
        (self.rb_sama if simpan_sama else self.rb_baru).setChecked(True)
        self.e_out = QLineEdit(c.get("output", "") or cf.get("lengkap", {}).get("output", ""))
        fs.addWidget(self.rb_baru)
        fs.addWidget(self.e_out, 1)
        fs.addWidget(ui.buat_tombol("Pilih…", lambda: app.pilih_folder(self.e_out, "Folder hasil")))
        fs.addWidget(self.rb_sama)
        fs.addWidget(ui.buat_tombol("Generate  ▶", self.generate, gaya="aksi"))
        lay.addLayout(fs)

        self.e_mulai.textChanged.connect(lambda *_: self._kalender())
        self.e_waktu.textChanged.connect(lambda *_: self._kalender())
        self._sig_daftar.connect(self._on_daftar)
        self._sig_baca.connect(self._on_baca)

    def _pilih(self):
        p, _ = QFileDialog.getOpenFileName(self, "Pilih file MC-0", "", "Excel (*.xlsx *.xlsm *.xls)")
        if p:
            self.e_file.setText(os.path.normpath(p))

    def scan(self):
        path = self.e_file.text().strip()
        if not os.path.isfile(path):
            ui.galat(self, self.windowTitle(), "Pilih file MC-0 dulu.")
            return
        self.b_scan.setEnabled(False)
        self.l_info.setText("Memeriksa sheet di file…")

        def kerja():
            try:
                import baca_rab as br
                self._sig_daftar.emit(br.daftar_sheet(path, self.AWALAN_MC0)[1], "")
            except BaseException as e:  # noqa: BLE001
                self._sig_daftar.emit(None, str(e))
        threading.Thread(target=kerja, daemon=True).start()

    def _on_daftar(self, daftar, err):
        self.b_scan.setEnabled(True)
        if err:
            self.l_info.setText("Gagal membaca file.")
            ui.galat(self, self.windowTitle(), err)
            return
        path = self.e_file.text().strip()
        dlg = PilihSheet(self, os.path.basename(path), daftar, _cfg_f(self.app).get("kurva", {}).get("sheet", ""), jenis="MC-0")
        if dlg.exec() == QDialog.DialogCode.Accepted and dlg.hasil:
            self._baca(path, dlg.hasil, dlg.kelompok)
        else:
            self.l_info.setText("Scan dibatalkan: sheet MC-0 belum dipilih.")

    def _baca(self, path, sheet, kelompok):
        self.b_scan.setEnabled(False)
        self.l_info.setText(f"Membaca sheet '{sheet}'…")

        def kerja():
            try:
                import baca_rab as br
                rab = br.baca(path, sheet=sheet, kelompok=kelompok, ikut_sembunyi=True)
                res = {"baris": self.jd.baris_dari_rab(rab), "sumber": self.jd.sumber_rab(rab),
                       "data": self.jd.data_database(path)}
                self._sig_baca.emit(res, sheet, "")
            except BaseException as e:  # noqa: BLE001
                self._sig_baca.emit(None, sheet, str(e))
        threading.Thread(target=kerja, daemon=True).start()

    def _on_baca(self, res, sheet, err):
        self.b_scan.setEnabled(True)
        if err:
            self.l_info.setText("Gagal membaca MC-0.")
            ui.galat(self, self.windowTitle(), err)
            return
        self.sheet = sheet
        self.baris = res["baris"]
        self.sumber = res.get("sumber")
        data = dict(_cfg_f(self.app).get("lengkap", {}).get("data", {}))
        data.update({k: v for k, v in res["data"].items() if v not in (None, "")})
        self.data = data
        mulai = self.jd.ke_tanggal(data.get("tglspk")) or self.jd.ke_tanggal(data.get("tglspmk"))
        if mulai:
            self.e_mulai.setText(mulai.strftime("%d/%m/%Y"))
        if data.get("waktu"):
            try:
                self.e_waktu.setText(str(int(float(str(data["waktu"]).split()[0]))))
            except ValueError:
                pass
        n = sum(1 for b in self.baris if b["jenis"] in ("item", "subitem"))
        self.l_info.setText(f"Sheet '{sheet}': {n} item, total bobot {sum(b.get('bobot', 0) for b in self.baris):.3f} %"
                            + ("" if res["data"] else "  ·  sheet Database tidak ada (ambil dari form Laporan Fisik)"))
        self.susun()

    @staticmethod
    def _int(v):
        try:
            return int(float(str(v).strip()))
        except ValueError:
            return 0

    def _kalender(self):
        self.minggu = self.jd.minggu_kalender(self.e_mulai.text().strip(), self._int(self.e_waktu.text()))
        if self.minggu:
            a, b = self.minggu[0][1], self.minggu[-1][2]
            self.l_minggu.setText(f"{len(self.minggu)} minggu ({a:%d/%m} – {b:%d/%m/%Y})")
        else:
            self.l_minggu.setText("Isi tgl SPK & waktu")
        return self.minggu

    def susun(self):
        if not self.baris:
            return
        if not self._kalender():
            ui.peringatan(self, self.windowTitle(), "Isi tanggal SPK (dd/mm/yyyy) dan waktu pelaksanaan (hari).")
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
                self.l_minggu.setText(self.l_minggu.text() + f"  ·  pola {b.get('n_proyek', '?')} proyek"
                                      + (f" ({ts} TS)" if ts else ""))
        except Exception:  # noqa: BLE001
            pass
        self._isi_tabel()

    def _isi_tabel(self):
        sel_rows = {it.row() for it in self.tv.selectedItems()}
        self.tv.blockSignals(True)
        self.tv.setRowCount(len(self.baris))
        for i, b in enumerate(self.baris):
            item = b["jenis"] in ("item", "subitem")
            mg = ""
            if item and b.get("mulai"):
                akhir = b["mulai"] + b["durasi"] - 1
                mg = str(b["mulai"]) if akhir == b["mulai"] else f"{b['mulai']}–{akhir}"
            ur = ("    - " if b["jenis"] == "subitem" else "") + b["uraian"]
            vals = (b["no"], ur, f"{b['bobot']:.3f}" if item else "", b.get("tahap", "") if item else "",
                    b.get("mulai", "") if item else "", b.get("durasi", "") if item else "", mg)
            ancs = ("center", "w", "e", "w", "center", "center", "center")
            for c, (val, anc) in enumerate(zip(vals, ancs)):
                self.tv.setItem(i, c, ui.item_tabel(val, anc, tebal=not item))
        for r in sel_rows:
            if r < len(self.baris):
                self.tv.selectRow(r)
        self.tv.blockSignals(False)
        self._gambar()

    def _pilih_baris(self):
        rows = sorted({it.row() for it in self.tv.selectedItems()})
        sel = [self.baris[r] for r in rows if 0 <= r < len(self.baris) and self.baris[r].get("mulai")]
        if sel:
            self.sp_mulai.setValue(int(sel[0]["mulai"]))
            self.sp_dur.setValue(int(sel[0]["durasi"]))

    def _terapkan(self):
        N = len(self.minggu)
        m, d = self.sp_mulai.value(), self.sp_dur.value()
        if not N or m < 1 or d < 1:
            return
        m = min(m, N)
        d = min(d, N - m + 1)
        for r in sorted({it.row() for it in self.tv.selectedItems()}):
            b = self.baris[r]
            if b["jenis"] in ("item", "subitem"):
                b["mulai"], b["durasi"] = m, d
                b.pop("porsi", None)
        self._isi_tabel()

    def _gambar(self):
        N = len(self.minggu)
        if not N:
            return
        per, kum = self.jd.rencana(self.baris, N)
        self.kurva_w.atur_data(
            [str(i + 1) for i in range(N)],
            [("Rencana", [v / 100.0 for v in kum], ui.warna("AKSEN"), False)],
            judul="Kurva S Rencana (%)",
            batang=per,
        )
        self.l_kum.setText("Kumulatif: " + "  ".join(f"{i + 1}:{v:.1f}" for i, v in enumerate(kum)))

    def generate(self):
        if not self.baris:
            ui.galat(self, self.windowTitle(), "Scan file MC-0 dulu.")
            return
        if not self._kalender():
            ui.galat(self, self.windowTitle(), "Isi tanggal SPK dan waktu pelaksanaan.")
            return
        N = len(self.minggu)
        if any(b.get("mulai") and b["mulai"] + b["durasi"] - 1 > N for b in self.baris):
            self.susun()
        path = self.e_file.text().strip()
        data = {k: (v.isoformat() if hasattr(v, "isoformat") else v) for k, v in self.data.items()}
        data["waktu"] = self.e_waktu.text().strip()
        mulai = self.jd.ke_tanggal(self.e_mulai.text().strip())
        data["tglspk"] = mulai.isoformat()
        jdw = {"minggu": [[n, a.isoformat(), b.isoformat()] for n, a, b in self.minggu], "baris": self.baris,
               "data": data, "pemeliharaan": self._int(self.e_pel.text()) or 180,
               "sumber": self.sumber}
        os.makedirs(self.app.data_app, exist_ok=True)
        pj = os.path.join(self.app.data_app, "jadwal_kurva.json")
        with open(pj, "w", encoding="utf-8") as f:
            json.dump(jdw, f, ensure_ascii=False, indent=1, default=str)
        out = self.e_out.text().strip() or os.path.dirname(path)
        gabung = self.rb_sama.isChecked()
        hasil = os.path.join(self.app.data_app if gabung else out, bl.nama_hasil("TS", out))
        cf = _cfg_f(self.app)
        cf["kurva"] = {
            "file": path, "sheet": self.sheet, "mulai": self.e_mulai.text(), "waktu": self.e_waktu.text(),
            "pemeliharaan": self.e_pel.text(), "simpan": "sama" if gabung else "baru", "output": self.e_out.text(),
        }
        _simpan_f(self.app)
        a = [os.path.join(self.app.here, "kurva_s.py"), "--jadwal", pj, "--output", hasil] + arg_logo(self.app)
        if str(self.sheet).strip().upper().startswith("CCO"):
            a += ["--nama-sheet", "TS Add"]
            hasil = os.path.join(os.path.dirname(hasil), bl.nama_hasil("Re-Schedule", out))
            a[a.index("--output") + 1] = hasil
        if gabung:
            a += ["--gabung-ke", path]
            hasil = path
        judul = self.windowTitle()
        self.accept()
        self.app.jalankan(a, judul, hasil=hasil)


class JendelaCCO(QDialog):
    """CCO / Addendum: file MC-0 -> (RAB addendum) -> tabel volume/harga CCO -> sheet CCO."""

    KOL = (("no", "No", 46, "center"), ("uraian", "Uraian Pekerjaan", 290, "w"), ("sat", "Sat", 50, "center"),
           ("v0", "Vol MC0", 80, "e"), ("h0", "Harga MC0", 100, "e"), ("v1", "Vol CCO ✎", 85, "e"),
           ("h1", "Harga CCO ✎", 100, "e"), ("ket", "Ket", 105, "w"))
    _sig_muat = Signal(object, str)

    def __init__(self, app):
        super().__init__(app)
        import cco
        import mc100
        self.app, self.cco, self.mc100 = app, cco, mc100
        self.rows, self.ppn = [], 0.11
        cf = _cfg_f(app)
        c = cf.get("cco", {})
        file_def, _ = _file_proyek(app, c.get("file", ""), "simpan" in c)
        ui.pasang_ikon(self)
        self.setWindowTitle("CCO / Addendum")
        self.resize(1120, 740)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(18, 16, 18, 16)
        lay.setSpacing(10)

        g = ui.Kartu()
        gl = QGridLayout(g)
        gl.setContentsMargins(16, 12, 16, 12)
        gl.setSpacing(8)
        self.e_file = QLineEdit(file_def)
        self.e_add = QLineEdit(c.get("addendum", ""))
        for i, (lb, ed, ket) in enumerate((
            ("File MC-0", self.e_file, "file berisi sheet MC O"),
            ("RAB addendum", self.e_add, "opsional: kosong = isi volume CCO langsung di tabel"),
        )):
            gl.addWidget(QLabel(lb), i, 0)
            gl.addWidget(ed, i, 1)
            gl.addWidget(ui.buat_tombol("Pilih…", lambda _=False, e=ed: self._pilih(e)), i, 2)
            lk = QLabel(ket)
            lk.setObjectName("kecil")
            gl.addWidget(lk, i, 3)
        gl.setColumnStretch(1, 1)
        lay.addWidget(g)

        h = QHBoxLayout()
        h.addWidget(QLabel("Berlaku mulai (dd/mm/yyyy)"))
        self.e_mulai = QLineEdit(c.get("mulai", ""))
        self.e_mulai.setFixedWidth(110)
        h.addWidget(self.e_mulai)
        h.addWidget(QLabel("Addendum ke-"))
        self.cb_ke = QComboBox()
        self.cb_ke.setEditable(True)
        self.cb_ke.addItems(["I", "II", "III", "IV"])
        self.cb_ke.setCurrentText(c.get("ke", "I"))
        self.cb_ke.setFixedWidth(75)
        h.addWidget(self.cb_ke)
        self.b_muat = ui.buat_tombol("Muat / Scan", self.muat, gaya="aksi")
        h.addWidget(self.b_muat)
        self.l_info = QLabel("")
        self.l_info.setObjectName("kecil")
        h.addWidget(self.l_info, 1)
        lay.addLayout(h)

        self.tv = QTableWidget()
        ui.atur_tabel(self.tv, self.KOL, stretch_kol=("uraian",), baris_tinggi=28)
        self.tv.cellDoubleClicked.connect(lambda *_: self._ubah())
        lay.addWidget(self.tv, 1)

        eb = QHBoxLayout()
        eb.addWidget(ui.buat_tombol("Ubah Baris (2× Klik)", self._ubah))
        eb.addWidget(ui.buat_tombol("+ Item Baru di Bawah", self._tambah, gaya="lembut"))
        eb.addWidget(ui.buat_tombol("Hapus Item Baru", self._hapus, gaya="bahaya"))
        eb.addStretch(1)
        self.l_tot = QLabel("")
        self.l_tot.setStyleSheet("font-weight: 700;")
        eb.addWidget(self.l_tot)
        lay.addLayout(eb)

        sb = QHBoxLayout()
        self.rb_sama = QRadioButton("Tambahkan sheet CCO ke file MC-0")
        self.rb_baru = QRadioButton("File baru di folder:")
        (self.rb_sama if c.get("simpan", "sama") == "sama" else self.rb_baru).setChecked(True)
        self.e_out = QLineEdit(c.get("output", ""))
        sb.addWidget(self.rb_sama)
        sb.addWidget(self.rb_baru)
        sb.addWidget(self.e_out, 1)
        sb.addWidget(ui.buat_tombol("Pilih…", lambda: app.pilih_folder(self.e_out, "Folder hasil")))
        sb.addWidget(ui.buat_tombol("Generate  ▶", self.generate, gaya="aksi"))
        lay.addLayout(sb)

        s2 = QHBoxLayout()
        self.cb_resch = QCheckBox("Buat juga Time Schedule RE - SCHEDULE (sheet 'TS Add', dari volume CCO)")
        self.cb_resch.setChecked(c.get("reschedule", True))
        self.e_pml = QLineEdit(str(c.get("pemeliharaan", 180)))
        self.e_pml.setFixedWidth(65)
        s2.addWidget(self.cb_resch)
        s2.addWidget(QLabel("Masa pemeliharaan (hari)"))
        s2.addWidget(self.e_pml)
        s2.addStretch(1)
        lay.addLayout(s2)

        self._sig_muat.connect(self._on_muat)

    def _pilih(self, ed):
        p, _ = QFileDialog.getOpenFileName(self, "Pilih file Excel", "", "Excel (*.xlsx *.xlsm *.xls)")
        if p:
            ed.setText(os.path.normpath(p))

    def muat(self):
        path, add = self.e_file.text().strip(), self.e_add.text().strip()
        if not os.path.isfile(path):
            ui.galat(self, self.windowTitle(), "Pilih file MC-0 dulu.")
            return
        sheet_add, kel = None, None
        if add:
            if not os.path.isfile(add):
                ui.galat(self, self.windowTitle(), "File RAB addendum tidak ditemukan.")
                return
            import baca_rab as br
            try:
                daftar = br.daftar_sheet(add)[1]
            except BaseException as e_:  # noqa: BLE001
                ui.galat(self, self.windowTitle(), str(e_))
                return
            dlg = PilihSheet(self, os.path.basename(add), daftar, jenis="RAB addendum")
            if dlg.exec() != QDialog.DialogCode.Accepted or not dlg.hasil:
                return
            sheet_add, kel = dlg.hasil, dlg.kelompok
        self.b_muat.setEnabled(False)
        self.l_info.setText("Membaca…")

        def kerja():
            try:
                mc = self.mc100.baca_mc0(path)
                rows = self.cco.baris_awal(mc)
                pesan = []
                if add:
                    import baca_rab as br
                    rab = br.baca(add, sheet=sheet_add, kelompok=kel, ikut_sembunyi=True)
                    self.cco.gabung_addendum(rows, rab, log=pesan.append)
                self._sig_muat.emit({"rows": rows, "ppn": mc["ppn"], "pesan": pesan}, "")
            except BaseException as e_:  # noqa: BLE001
                self._sig_muat.emit(None, str(e_))
        threading.Thread(target=kerja, daemon=True).start()

    def _on_muat(self, hasil, err):
        self.b_muat.setEnabled(True)
        if err:
            self.l_info.setText("Gagal membaca.")
            ui.galat(self, self.windowTitle(), err)
            return
        self.rows, self.ppn = hasil["rows"], hasil["ppn"]
        self.l_info.setText(" ".join(hasil["pesan"]) or "Volume CCO = MC-0; klik 2× baris untuk ubah.")
        self._isi()

    def _isi(self):
        cur = self.tv.currentRow()
        self.tv.setRowCount(len(self.rows))
        fmt = lambda v, d=2: "" if v is None else f"{v:,.{d}f}"  # noqa: E731
        gelap = ui.apakah_gelap()
        for i, r in enumerate(self.rows):
            item = r["jenis"] in ("item", "subitem")
            bg = None
            if r.get("baru"):
                bg = "#5C4813" if gelap else "#FFF2CC"
            elif item and (r.get("vol1") != r.get("vol0") or r.get("harga1") != r.get("harga0")):
                bg = "#1E4D30" if gelap else "#E2EFDA"
            ket = "item baru" if r.get("baru") else ("" if not item else (
                "tambah" if (r.get("vol1") or 0) > (r.get("vol0") or 0) else
                "kurang" if (r.get("vol1") or 0) < (r.get("vol0") or 0) else ""))
            vals = (
                r.get("no") or "",
                ("    - " if r["jenis"] == "subitem" else "") + (r.get("uraian") or ""),
                r.get("sat") or "",
                fmt(r.get("vol0")) if item else "",
                fmt(r.get("harga0"), 0) if item else "",
                fmt(r.get("vol1")) if item else "",
                fmt(r.get("harga1"), 0) if item else "",
                ket,
            )
            for c, ((_, _, _, anc), val) in enumerate(zip(self.KOL, vals)):
                self.tv.setItem(i, c, ui.item_tabel(val, anc, warna_bg=bg, tebal=not item))
        if 0 <= cur < len(self.rows):
            self.tv.selectRow(cur)
        rk = self.cco.ringkas(self.rows)
        self.l_tot.setText(f"MC0 Rp {rk['mc0']:,.0f}  →  CCO Rp {rk['cco']:,.0f}   "
                           f"(+{rk['tambah']:,.0f} / -{rk['kurang']:,.0f}; {rk['baru']} item baru)")

    def _dialog(self, judul, r):
        d = QDialog(self)
        ui.pasang_ikon(d)
        d.setWindowTitle(judul)
        d.resize(500, 220)
        lay = QVBoxLayout(d)
        lay.setContentsMargins(18, 16, 18, 16)
        grid = QGridLayout()
        eds = {}
        for i, (k, lb) in enumerate((("uraian", "Uraian"), ("sat", "Satuan"), ("vol1", "Volume CCO"),
                                     ("harga1", "Harga satuan CCO"))):
            grid.addWidget(QLabel(lb), i, 0)
            ed = QLineEdit("" if r.get(k) is None else str(r.get(k)))
            ed.setReadOnly(not (r.get("baru") or k in ("vol1", "harga1")))
            eds[k] = ed
            grid.addWidget(ed, i, 1)
        grid.setColumnStretch(1, 1)
        lay.addLayout(grid)
        hasil = {}

        def ok():
            try:
                for k in ("vol1", "harga1"):
                    t = eds[k].text().strip().replace(",", ".")
                    hasil[k] = float(t) if t else 0.0
            except ValueError:
                ui.galat(d, judul, "Volume / harga harus angka.")
                return
            hasil["uraian"] = eds["uraian"].text().strip()
            hasil["sat"] = eds["sat"].text().strip() or None
            d.accept()

        bb = QHBoxLayout()
        bb.addStretch(1)
        bb.addWidget(ui.buat_tombol("Batal", d.reject))
        bb.addWidget(ui.buat_tombol("OK", ok, gaya="aksi"))
        lay.addLayout(bb)
        return hasil if d.exec() == QDialog.DialogCode.Accepted else None

    def _ubah(self):
        i = self.tv.currentRow()
        if not (0 <= i < len(self.rows)) or self.rows[i]["jenis"] not in ("item", "subitem"):
            return
        h = self._dialog("Ubah Baris CCO", self.rows[i])
        if h:
            self.rows[i].update(h if self.rows[i].get("baru") else {"vol1": h["vol1"], "harga1": h["harga1"]})
            self._isi()

    def _tambah(self):
        i = self.tv.currentRow()
        if not (0 <= i < len(self.rows)):
            ui.info(self, self.windowTitle(), "Pilih baris tempat item baru disisipkan (di bawahnya).")
            return
        h = self._dialog("Item Baru (Hanya di CCO)", {"baru": True})
        if h and h.get("uraian"):
            jenis = "subitem" if self.rows[i]["jenis"] == "subitem" else "item"
            self.rows.insert(i + 1, dict(h, jenis=jenis, no="", vol0=None, harga0=None, baru=True))
            self.cco._nomori(self.rows)
            self._isi()
            self.tv.selectRow(i + 1)

    def _hapus(self):
        i = self.tv.currentRow()
        if not (0 <= i < len(self.rows)) or not self.rows[i].get("baru"):
            ui.info(self, self.windowTitle(), "Hanya item baru yang bisa dihapus; item MC-0 cukup diberi volume CCO 0.")
            return
        del self.rows[i]
        self.cco._nomori(self.rows)
        self._isi()

    def generate(self):
        import jadwal as jd
        if not self.rows:
            ui.galat(self, self.windowTitle(), "Klik Muat / Scan dulu.")
            return
        mulai = jd.ke_tanggal(self.e_mulai.text().strip())
        if not mulai:
            ui.galat(self, self.windowTitle(), "Isi tanggal addendum berlaku (dd/mm/yyyy).")
            return
        path = self.e_file.text().strip()
        os.makedirs(self.app.data_app, exist_ok=True)
        pj = os.path.join(self.app.data_app, "baris_cco.json")
        with open(pj, "w", encoding="utf-8") as f_:
            json.dump(self.rows, f_, ensure_ascii=False, default=str)
        pd = os.path.join(self.app.data_app, "data_lengkap.json")
        cf = _cfg_f(self.app)
        with open(pd, "w", encoding="utf-8") as f_:
            json.dump(cf.get("lengkap", {}).get("data", {}), f_, ensure_ascii=False)
        gabung = self.rb_sama.isChecked()
        out = self.e_out.text().strip() or os.path.dirname(path)
        ke = self.cb_ke.currentText().strip() or "I"
        hasil = os.path.join(self.app.data_app if gabung else out, bl.nama_hasil(f"CCO {ke}", out))
        cf["cco"] = {
            "file": path, "addendum": self.e_add.text(), "mulai": self.e_mulai.text(), "ke": ke,
            "simpan": "sama" if gabung else "baru", "output": self.e_out.text(),
            "reschedule": self.cb_resch.isChecked(), "pemeliharaan": self.e_pml.text().strip(),
        }
        _simpan_f(self.app)
        a = [os.path.join(self.app.here, "cco.py"), path, "--output", hasil, "--mulai", mulai.isoformat(),
             "--ke", ke, "--baris", pj, "--data", pd] + arg_logo(self.app)
        if gabung:
            a += ["--gabung-ke", path]
            hasil = path
        if self.cb_resch.isChecked():
            a += ["--reschedule", "--pemeliharaan", self.e_pml.text().strip() or "180"]
        judul = self.windowTitle()
        self.accept()
        self.app.jalankan(a, judul, hasil=hasil)


class JendelaMasukan(QDialog):
    """Pilih file masukan + cara simpan untuk Mingguan / Bulanan / Harian / MC-100 / Realisasi."""

    INFO = {
        "harian": ("Buat Laporan Harian", "File laporan fisik yang berisi sheet Laporan Mingguan", [("MINGGUAN",)]),
        "mingguan": ("Buat Laporan Mingguan", "File yang berisi sheet TS (Kurva S)", [("TS", "TIME SCHEDULE", "KURVA S")]),
        "bulanan": ("Buat Laporan Bulanan", "File yang berisi sheet Mingguan (rekap tiap 4 minggu)", [("MINGGUAN",)]),
        "mc100": ("Buat MC-100", "File yang berisi sheet MC-0 (MC O) dan Mingguan",
                  [("MC O", "MC-0", "MC 0", "MC0", "MC.O"), ("MINGGUAN",)]),
        "realpel": ("Buat Realisasi Pelaksanaan", "File yang berisi sheet TS (Kurva S) dan Laporan Mingguan",
                    [("TS", "TIME SCHEDULE", "KURVA S"), ("MINGGUAN",)]),
    }
    SKRIP = {"mingguan": ("mingguan.py", "Mingguan"), "bulanan": ("bulanan.py", "Bulanan"),
             "mc100": ("mc100.py", "MC100"), "realpel": ("realisasi.py", "Real Pel")}

    def __init__(self, app, jenis):
        super().__init__(app)
        self.app, self.jenis = app, jenis
        self.ok = False
        self.ada_add = False
        judul, ket, self.butuh = self.INFO[jenis]
        cf = _cfg_f(app)
        c = cf.get("masukan_" + jenis, {})
        file_def, _ = _file_proyek(app, c.get("file", ""), "simpan" in c)
        ui.pasang_ikon(self)
        self.setWindowTitle(judul)
        self.resize(740, 420)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(20, 18, 20, 18)
        lay.setSpacing(12)

        jdl = QLabel(ket)
        jdl.setStyleSheet("font-size: 14px; font-weight: 700;")
        lay.addWidget(jdl)

        rf = QHBoxLayout()
        self.e_file = QLineEdit(file_def)
        rf.addWidget(self.e_file, 1)
        rf.addWidget(ui.buat_tombol("Pilih…", self._pilih))
        lay.addLayout(rf)
        self.l_cek = QLabel("")
        self.l_cek.setObjectName("kecil")
        lay.addWidget(self.l_cek)

        gs = ui.Grup("Simpan Hasil")
        self.rb_baru = QRadioButton("File baru di folder:")
        self.rb_sama = QRadioButton("Tambahkan ke file masukan (dicadangkan dulu ke _cadangan)")
        simpan_sama = (c.get("simpan") == "sama") if "simpan" in c else bool(cf.get("file_kerja"))
        (self.rb_sama if simpan_sama else self.rb_baru).setChecked(True)
        ro = QHBoxLayout()
        self.e_out = QLineEdit(c.get("output", "") or cf.get("lengkap", {}).get("output", ""))
        ro.addWidget(self.rb_baru)
        ro.addWidget(self.e_out, 1)
        ro.addWidget(ui.buat_tombol("Pilih…", lambda: app.pilih_folder(self.e_out, "Folder hasil")))
        gs.lay_isi.addLayout(ro)
        gs.lay_isi.addWidget(self.rb_sama)
        lay.addWidget(gs)

        if jenis == "mingguan":
            gm = ui.Grup("Kolom 'Dalam Minggu Ini' & Addendum")
            self.rb_draf = QRadioButton("Draf dari rencana kurva S (koreksi sesuai lapangan di Excel)")
            self.rb_kosong = QRadioButton("Kosong (diisi sendiri tiap minggu di Excel)")
            (self.rb_kosong if c.get("isi") == "kosong" else self.rb_draf).setChecked(True)
            gm.lay_isi.addWidget(self.rb_draf)
            gm.lay_isi.addWidget(self.rb_kosong)
            self.cb_add = QCheckBox("Mingguan Add: sejak addendum (dasar TS Add / CCO)")
            self.l_add = QLabel("")
            self.l_add.setObjectName("kecil")
            gm.lay_isi.addWidget(self.cb_add)
            gm.lay_isi.addWidget(self.l_add)
            lay.addWidget(gm)

        if jenis in ("mingguan", "bulanan"):
            rp = QHBoxLayout()
            rp.addWidget(QLabel("Minggu ke-" if jenis == "mingguan" else "Bulan ke-"))
            self.cb_per = QComboBox()
            self.cb_per.setEditable(True)
            self.cb_per.addItems(["semua", "terakhir"])
            self.cb_per.setCurrentText(c.get("periode", "semua"))
            self.cb_per.setFixedWidth(120)
            rp.addWidget(self.cb_per)
            lk = QLabel("Mis. 5 · 3-5 · 1,3,5 · terakhir · semua")
            lk.setObjectName("kecil")
            rp.addWidget(lk, 1)
            lay.addLayout(rp)

        bb = QHBoxLayout()
        bb.addStretch(1)
        bb.addWidget(ui.buat_tombol("Batal", self.reject))
        bb.addWidget(ui.buat_tombol("Generate  ▶" if jenis in self.SKRIP else "Lanjut  ▶", self.lanjut, gaya="aksi"))
        lay.addLayout(bb)

        self.e_file.textChanged.connect(lambda *_: self._cek())
        self._cek()

    def _pilih(self):
        p, _ = QFileDialog.getOpenFileName(self, "Pilih file Excel", "", "Excel (*.xlsx *.xlsm)")
        if p:
            self.e_file.setText(os.path.normpath(p))

    def _cek(self):
        p = self.e_file.text().strip()
        self.ok = False
        if not p or not os.path.isfile(p):
            self.l_cek.setText("Pilih file .xlsx terlebih dulu.")
            return
        try:
            import openpyxl
            nama = openpyxl.load_workbook(p, read_only=True).sheetnames
        except Exception as e:  # noqa: BLE001
            self.l_cek.setText(f"⚠ Tidak bisa dibaca: {e}")
            return
        ada, kurang = [], []
        for kel in self.butuh:
            cocok = [n for n in nama if n.strip().upper() == kel[0] or n.strip().upper().startswith(kel)]
            (ada if cocok else kurang).append(cocok[0] if cocok else kel[0])
        if self.jenis == "mingguan":
            self.ada_add = any(n.strip().upper() in ("TS ADD", "SC ADD") for n in nama)
            self.l_add.setText("✓ sheet TS Add (RE - SCHEDULE) ada di file ini" if self.ada_add else
                               "Belum ada sheet TS Add: buat dulu lewat CCO / Addendum")
        if not kurang:
            self.ok = True
            self.l_cek.setText("✓ Ditemukan sheet: " + ", ".join(ada))
        else:
            self.l_cek.setText("⚠ Sheet " + " & ".join(kurang) + " tidak ada di file ini")

    def lanjut(self):
        if not self.ok:
            ui.galat(self, self.windowTitle(), "File masukan belum sesuai (lihat keterangan).")
            return
        if self.jenis == "mingguan" and self.cb_add.isChecked() and not self.ada_add:
            ui.galat(self, self.windowTitle(), "Mingguan Add butuh sheet TS Add (RE - SCHEDULE) di file ini.")
            return
        p = self.e_file.text().strip()
        out = self.e_out.text().strip() or os.path.join(os.path.dirname(p), "LAPORAN FISIK")
        periode = self.cb_per.currentText().strip() if hasattr(self, "cb_per") else "semua"
        periode = periode or "semua"
        if self.jenis in ("mingguan", "bulanan"):
            try:
                bl.pilih_periode(periode, range(1, 60))
            except SystemExit as e:
                ui.galat(self, self.windowTitle(), str(e))
                return
        isi_v = "kosong" if (self.jenis == "mingguan" and self.rb_kosong.isChecked()) else "draf"
        gabung = self.rb_sama.isChecked()
        cf = _cfg_f(self.app)
        cf["masukan_" + self.jenis] = {
            "file": p, "simpan": "sama" if gabung else "baru", "output": self.e_out.text(),
            "isi": isi_v, "periode": periode,
        }
        _simpan_f(self.app)
        if self.jenis in self.SKRIP:
            skrip, awalan = self.SKRIP[self.jenis]
            hasil = os.path.join(self.app.data_app if gabung else out, bl.nama_hasil(awalan, out))
            os.makedirs(os.path.dirname(hasil), exist_ok=True)
            pj = os.path.join(self.app.data_app, "data_lengkap.json")
            os.makedirs(self.app.data_app, exist_ok=True)
            with open(pj, "w", encoding="utf-8") as f_:
                json.dump(cf.get("lengkap", {}).get("data", {}), f_, ensure_ascii=False)
            a = [os.path.join(self.app.here, skrip), p, "--output", hasil, "--data", pj] + arg_logo(self.app)
            if self.jenis in ("mingguan", "bulanan"):
                a += ["--minggu" if self.jenis == "mingguan" else "--bulan", periode]
            if self.jenis == "mingguan":
                a += ["--isi", isi_v]
                if self.cb_add.isChecked():
                    a.append("--add")
                    hasil = os.path.join(os.path.dirname(hasil), bl.nama_hasil("Mingguan Add", out))
                    a[a.index("--output") + 1] = hasil
            if gabung:
                a += ["--gabung-ke", p]
                hasil = p
            judul = self.windowTitle()
            self.accept()
            self.app.jalankan(a, judul, hasil=hasil)
            return

        a = [os.path.join(self.app.here, "laporan_fisik.py"), p, "--output", out]
        if gabung:
            a.append("--gabung-ke")
        self.accept()
        if self.jenis == "harian":
            JendelaGenerate(self.app, a).exec()


class JendelaGenerate(QDialog):
    """Generate Laporan Harian (hari libur, RAB perencanaan / AHSP, AI lokal alat)."""

    def __init__(self, app, arg):
        super().__init__(app)
        self.app, self.arg = app, arg
        cf = _cfg_f(app)
        c = cf.get("generate", {})
        ui.pasang_ikon(self)
        self.setWindowTitle("Generate Laporan Harian")
        self.resize(660, 620)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(18, 16, 18, 16)
        lay.setSpacing(12)

        gp = ui.Grup("Periode & Output")
        r1 = QHBoxLayout()
        r1.addWidget(QLabel("Minggu ke-"))
        self.cb_mg = QComboBox()
        self.cb_mg.setEditable(True)
        self.cb_mg.addItems(["terakhir", "semua"])
        self.cb_mg.setCurrentText(c.get("minggu", "terakhir"))
        self.cb_mg.setFixedWidth(130)
        r1.addWidget(self.cb_mg)
        lk = QLabel("Tulis 7 · 5-7 · 1,3,5 · terakhir · semua")
        lk.setObjectName("kecil")
        r1.addWidget(lk, 1)
        gp.lay_isi.addLayout(r1)
        self.cb_pdf = QCheckBox("Buat juga PDF (Excel di Windows / LibreOffice)")
        self.cb_pdf.setChecked(c.get("pdf", True))
        gp.lay_isi.addWidget(self.cb_pdf)
        lay.addWidget(gp)

        gl = ui.Grup("Tanggal Libur (Harian)",
                     catatan="Semua hari dihitung hari kerja kecuali tanggal di daftar ini (format: 17-08-2026 atau 17 Agustus 2026).")
        bl_ = QHBoxLayout()
        self.e_tl = QLineEdit()
        self.e_tl.setPlaceholderText("17-08-2026")
        self.e_kl = QLineEdit()
        self.e_kl.setPlaceholderText("Keterangan libur")
        bl_.addWidget(QLabel("Tanggal"))
        bl_.addWidget(self.e_tl)
        bl_.addWidget(QLabel("Ket."))
        bl_.addWidget(self.e_kl, 1)
        bl_.addWidget(ui.buat_tombol("Tambah", self.tambah_libur, gaya="lembut"))
        gl.lay_isi.addLayout(bl_)

        bl2 = QHBoxLayout()
        self.lb_libur = QListWidget()
        self.lb_libur.setMaximumHeight(110)
        bl2.addWidget(self.lb_libur, 1)
        bl2.addWidget(ui.buat_tombol("Hapus", self.hapus_libur, gaya="bahaya"))
        gl.lay_isi.addLayout(bl2)
        self.libur = list(cf.get("libur", []))
        self._isi_libur()
        lay.addWidget(gl)

        ga = ui.Grup("RAB Perencanaan / File Analisa & AI Lokal")
        ra = QHBoxLayout()
        self.e_ahsp = QLineEdit(c.get("ahsp", "") or cf.get("lengkap", {}).get("analisa", ""))
        ra.addWidget(self.e_ahsp, 1)
        ra.addWidget(ui.buat_tombol("Pilih…", self.pilih_ahsp))
        ra.addWidget(ui.buat_tombol("Buat Template", self.buat_ahsp))
        ga.lay_isi.addLayout(ra)
        model = app.cb_model.currentText().strip() if hasattr(app, "cb_model") else ""
        self.model_ai = model if model and model != TANPA_AI else "qwen3:4b-instruct"
        self.cb_alat_ai = QCheckBox(f"Alat ditalar AI lokal ({self.model_ai}); aturan bawaan bila AI mati")
        self.cb_alat_ai.setChecked(c.get("alat_ai", False))
        ga.lay_isi.addWidget(self.cb_alat_ai)
        lay.addWidget(ga)

        bb = QHBoxLayout()
        bb.addStretch(1)
        bb.addWidget(ui.buat_tombol("Batal", self.reject))
        bb.addWidget(ui.buat_tombol("Generate  ▶", self.mulai, gaya="aksi"))
        lay.addLayout(bb)

    def _isi_libur(self):
        self.lb_libur.clear()
        self.libur.sort(key=lambda x: x[0])
        for iso, ket in self.libur:
            t = dt.datetime.strptime(iso, "%Y-%m-%d")
            self.lb_libur.addItem(f"{HARI_ID[t.weekday()]}, {t.day:02d} {bl.BULAN[t.month - 1]} {t.year}"
                                  + (f"  —  {ket}" if ket else ""))

    def tambah_libur(self):
        t = bl.parse_tgl(self.e_tl.text().strip())
        if not t:
            ui.galat(self, "Tanggal Libur", "Tulis tanggal seperti 17-08-2026 atau 17 Agustus 2026.")
            return
        iso = t.strftime("%Y-%m-%d")
        self.libur = [x for x in self.libur if x[0] != iso] + [[iso, self.e_kl.text().strip()]]
        self.e_tl.clear()
        self.e_kl.clear()
        self._isi_libur()

    def hapus_libur(self):
        r = self.lb_libur.currentRow()
        if 0 <= r < len(self.libur):
            del self.libur[r]
            self._isi_libur()

    def pilih_ahsp(self):
        p, _ = QFileDialog.getOpenFileName(self, "Pilih file AHSP", "", "Excel (*.xlsx)")
        if p:
            self.e_ahsp.setText(os.path.normpath(p))

    def buat_ahsp(self):
        p = self.e_ahsp.text().strip() or os.path.join(self.app.data_app, "AHSP.xlsx")
        if os.path.exists(p) and not ui.tanya_ya_tidak(
                self, "AHSP", f"File sudah ada:\n{p}\n\nBuat file baru dengan nama lain?"):
            self.app._buka_path(p)
            return
        if os.path.exists(p):
            p, _ = QFileDialog.getSaveFileName(self, "Simpan template AHSP", "AHSP baru.xlsx", "Excel (*.xlsx)")
            if not p:
                return
        os.makedirs(os.path.dirname(p), exist_ok=True)
        self.e_ahsp.setText(p)
        self.app.jalankan(self.arg + ["--buat-ahsp", p], "Buat template AHSP")

    def mulai(self):
        mg = self.cb_mg.currentText().strip() or "terakhir"
        try:
            bl.pilih_periode(mg, range(1, len(bl.ROMAWI)))
        except SystemExit as e:
            ui.galat(self, "Periode", str(e))
            return
        cf = _cfg_f(self.app)
        cf["generate"] = {
            "jenis": ["harian"], "minggu": mg, "bulan": "terakhir",
            "output": "gabung", "pdf": self.cb_pdf.isChecked(),
            "ahsp": self.e_ahsp.text().strip(), "alat_ai": self.cb_alat_ai.isChecked(),
        }
        cf["libur"] = self.libur
        _simpan_f(self.app)
        a = self.arg + ["--generate", "harian", "--minggu", mg, "--bulan", "terakhir"]
        if self.libur:
            a += ["--libur", "; ".join(f"{iso}={ket}" if ket else iso for iso, ket in self.libur)]
        if not self.cb_pdf.isChecked():
            a.append("--tanpa-pdf")
        if self.e_ahsp.text().strip() and os.path.exists(self.e_ahsp.text().strip()):
            a += ["--ahsp", self.e_ahsp.text().strip()]
        if self.cb_alat_ai.isChecked():
            a += ["--alat-ai", "--model", self.model_ai]
        self.accept()
        self.app.jalankan(a, "Generate Laporan Harian")
