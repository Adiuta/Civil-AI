#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Tabel laporan fisik seperti sheet Excel (Qt), dari data proyek (data_fisik):
  - PanelMC0     : KONTRAK | MC.O | tambah | kurang | bobot. Volume MC.O (hasil ukur ulang) bisa diedit;
                   uraian / satuan / volume kontrak / harga diedit di tab RAB.
  - PanelBulanan : Laporan Bulanan per bulan (rekap 4 minggu dari Laporan Mingguan) — hanya tampil.
  - PanelMC100   : KONTRAK | MC.O | MC.100 (volume = realisasi s/d minggu terakhir) — hanya tampil.
"""
from PySide6.QtCore import Qt
from PySide6.QtWidgets import QAbstractItemView, QComboBox, QHBoxLayout, QLabel, QTableWidget, QVBoxLayout

import data_fisik as df

from . import komponen as ui
from . import tema
from .editor_fisik import _PanelData, _sel, _tinggi_tabel
from .panel_fisik import angka, baca_angka


def _kartu_tabel(induk_lay, kolom, stretch=("uraian",), catatan="", edit=False):
    k = ui.Kartu()
    kl = QVBoxLayout(k)
    kl.setContentsMargins(12, 12, 12, 12)
    kl.setSpacing(8)
    tv = QTableWidget()
    ui.atur_tabel(tv, kolom, stretch_kol=stretch, baris_tinggi=30, pilih="single")
    if edit:
        tv.setEditTriggers(QAbstractItemView.EditTrigger.DoubleClicked |
                           QAbstractItemView.EditTrigger.EditKeyPressed |
                           QAbstractItemView.EditTrigger.AnyKeyPressed)
        tv.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectItems)
    tv.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
    kl.addWidget(tv)
    if catatan:
        c = QLabel(catatan)
        c.setObjectName("kecil")
        c.setWordWrap(True)
        kl.addWidget(c)
    induk_lay.addWidget(k)
    return tv


def _baris_total(tv, label, nilai, kolom_nilai, n_kolom):
    """Baris REAL COST / PPN / TOTAL / PEMBULATAN: nilai {kolom: angka}."""
    r = tv.rowCount()
    tv.insertRow(r)
    for c in range(n_kolom):
        tv.setItem(r, c, _sel(""))
    tv.setItem(r, 1, _sel(label, "e", tebal=True))
    for c, v in nilai.items():
        tv.setItem(r, c, _sel(angka(v, 2), "e", tebal=True))


def _isi_total(tv, total, peta, n_kolom, ppn_persen):
    """peta = {kolom: dict total (rc, ppn, total, bulat)}."""
    for lb, key in (("REAL COST", "rc"), (f"PPN {ppn_persen:g}%", "ppn"), ("TOTAL", "total"),
                    ("PEMBULATAN", "bulat")):
        _baris_total(tv, lb, {c: t[key] for c, t in peta.items()}, peta, n_kolom)


def _kiri(b):
    item = b["jenis"] in ("item", "subitem")
    judul = b["jenis"] in ("grup", "subgrup")
    ur = ("    – " if b["jenis"] == "subitem" else "") + (b.get("uraian") or "")
    return item, judul, [b.get("no") if b["jenis"] != "subitem" else "", ur]


# ------------------------------------------------------------------ MC-0
KOLOM_MC0 = (("no", "No", 46, "center"), ("uraian", "Item Pekerjaan", 260, "w"), ("sat", "Sat", 50, "center"),
             ("vk", "Kontrak Vol", 80, "e"), ("hk", "Harga Sat.", 100, "e"), ("jk", "Jumlah Kontrak", 116, "e"),
             ("vm", "MC.O Vol ✎", 84, "e"), ("jm", "Jumlah MC.O", 116, "e"), ("vt", "Tambah Vol", 76, "e"),
             ("jt", "Tambah Rp", 100, "e"), ("vkr", "Kurang Vol", 76, "e"), ("jkr", "Kurang Rp", 100, "e"),
             ("bobot", "Bobot %", 68, "e"))
K_VM = 6


class PanelMC0(_PanelData):
    def __init__(self, konteks, parent=None):
        super().__init__(konteks, parent)
        self._mengisi = False
        self._idx = []
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(12)
        atas = ui.baris_polos()
        al = QHBoxLayout(atas)
        al.setContentsMargins(4, 0, 4, 0)
        self.lbl = QLabel("")
        self.lbl.setObjectName("sub")
        al.addWidget(self.lbl, 1)
        self.p_k = ui.Pil("Kontrak —", "KARTU_2", "REDUP")
        self.p_m = ui.Pil("MC-0 —", "AKSEN_LEMBUT", "AKSEN")
        self.p_tk = ui.Pil("—")
        for p in (self.p_k, self.p_m, self.p_tk):
            al.addWidget(p)
        lay.addWidget(atas)
        self.tv = _kartu_tabel(lay, KOLOM_MC0, edit=True, catatan=(
            "MC.O Vol = volume hasil ukur ulang MC-0 (kosongkan = sama dengan kontrak); selisihnya jadi pekerjaan "
            "tambah / kurang dan bobot jadwal ikut volume MC-0. Uraian, satuan, volume kontrak & harga diubah di tab "
            "RAB. Perubahan perlu 'Bangun Ulang Excel'."))
        self.tv.itemChanged.connect(self._ubah)
        lay.addStretch(1)

    def muat(self):
        d = self.kt.data
        self._mengisi = True
        self.tv.setRowCount(0)
        self._idx = []
        if not d or not (d.get("rab") or {}).get("baris"):
            self._mengisi = False
            self.lbl.setText("MC-0 belum ada (RAB belum ada di data proyek).")
            _tinggi_tabel(self.tv)
            return
        t = df.tabel_mc0(d)
        c_edit, c_ukur = tema.warna("AKSEN_LEMBUT"), ("#5C4813" if tema.apakah_gelap() else "#FFF2CC")
        for b in t["baris"]:
            r = self.tv.rowCount()
            self.tv.insertRow(r)
            self._idx.append(b["i"])
            item, judul, kiri = _kiri(b)
            if item:
                nilai = kiri + [b["sat"], angka(b["vol"]), angka(b["harga"], 2), angka(b["jumlah"], 2),
                                angka(b["vol_mc0"]), angka(b["jumlah_mc0"], 2), angka(b["tambah"] or None),
                                angka(b["j_tambah"] or None, 2), angka(b["kurang"] or None),
                                angka(b["j_kurang"] or None, 2),
                                angka(b["bobot"], 3, False) if b.get("bobot") is not None else ""]
            else:
                nilai = kiri + [""] * (len(KOLOM_MC0) - 2)
            for c, v in enumerate(nilai):
                bisa = item and c == K_VM
                bg = (c_ukur if b.get("ukur") else c_edit) if bisa else None
                fg = None
                if item and c in (8, 9) and b["tambah"]:
                    fg = tema.warna("SUKSES")
                if item and c in (10, 11) and b["kurang"]:
                    fg = tema.warna("BAHAYA")
                self.tv.setItem(r, c, _sel(v, KOLOM_MC0[c][3], edit=bisa, tebal=judul, bg=bg, fg=fg,
                                           tip=b.get("uraian", "") if c == 1 else ""))
        n = len(KOLOM_MC0)
        _isi_total(self.tv, t, {5: t["kontrak"], 7: t["mc0"]}, n, t["ppn_persen"])
        self._idx += [None] * 4
        self._mengisi = False
        self.p_k.atur(f"Kontrak Rp {angka(t['kontrak']['total'], 0)}")
        self.p_m.atur(f"MC-0 Rp {angka(t['mc0']['total'], 0)}")
        sel = t["mc0"]["rc"] - t["kontrak"]["rc"]
        self.p_tk.atur(f"Tambah {angka(t['tambah'], 0)} · Kurang {angka(t['kurang'], 0)}",
                       "SUKSES_LEMBUT" if sel >= 0 else "BAHAYA_LEMBUT", "SUKSES" if sel >= 0 else "BAHAYA")
        n_ukur = sum(1 for b in t["baris"] if b.get("ukur"))
        self.lbl.setText(f"{sum(1 for b in t['baris'] if b['jenis'] in ('item', 'subitem'))} item · "
                         f"{n_ukur} item volume MC.O diukur ulang (kuning)")
        _tinggi_tabel(self.tv)

    def _ubah(self, it):
        if self._mengisi or it.column() != K_VM:
            return
        r, kol = it.row(), it.column()
        i = self._idx[r] if r < len(self._idx) else None
        if i is None:
            return
        try:
            v = baca_angka(it.text())
            if v is not None and v < 0:
                raise ValueError
        except ValueError:
            ui.peringatan(self, "MC-0", f"'{it.text()}' bukan angka volume.")
            self.muat()
            return
        df.set_vol_mc0(self.kt.data, i, v)
        self.muat()
        self.tv.setCurrentCell(min(r + 1, self.tv.rowCount() - 1), kol)
        self._simpan()


# ------------------------------------------------------------------ Laporan Bulanan (hanya tampil)
KOLOM_BL = (("no", "No", 46, "center"), ("uraian", "Uraian Pekerjaan", 300, "w"), ("vol", "Volume", 78, "e"),
            ("sat", "Sat", 52, "center"), ("bobot", "Bobot %", 70, "e"), ("lalu", "s/d Bulan Lalu", 100, "e"),
            ("ini", "Dalam Bulan Ini", 106, "e"), ("sd", "s/d Bulan Ini", 96, "e"), ("pct", "% Pek.", 72, "e"),
            ("thd", "% thd Bobot", 88, "e"))


class PanelBulanan(_PanelData):
    def __init__(self, konteks, parent=None):
        super().__init__(konteks, parent)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(12)
        atas = ui.baris_polos()
        al = QHBoxLayout(atas)
        al.setContentsMargins(4, 0, 4, 0)
        al.setSpacing(8)
        self.b_kiri = ui.buat_tombol("‹", lambda: self._geser(-1))
        self.b_kanan = ui.buat_tombol("›", lambda: self._geser(1))
        self.cb = QComboBox()
        self.cb.setMinimumWidth(360)
        self.cb.currentIndexChanged.connect(lambda _i: self.isi())
        al.addWidget(self.b_kiri)
        al.addWidget(self.cb)
        al.addWidget(self.b_kanan)
        al.addStretch(1)
        self.p_ren = ui.Pil("Rencana —", "AKSEN_LEMBUT", "AKSEN")
        self.p_real = ui.Pil("Realisasi —", "SUKSES_LEMBUT", "SUKSES")
        self.p_dev = ui.Pil("Deviasi —")
        for p in (self.p_ren, self.p_real, self.p_dev):
            al.addWidget(p)
        lay.addWidget(atas)
        self.tv = _kartu_tabel(lay, KOLOM_BL, catatan=(
            "Laporan Bulanan = rekap Laporan Mingguan (bulan I = minggu 1–4, II = 5–8, ...): hanya tampil. Ubah "
            "volume di tab Laporan Mingguan; tabel ini ikut berubah."))
        lay.addStretch(1)

    def muat(self):
        d = self.kt.data
        lama = self.cb.currentData()
        self.cb.blockSignals(True)
        self.cb.clear()
        if d:
            daftar = [b for b, _ in df.daftar_bulan(d)]
            for b in daftar:
                self.cb.addItem(df.label_bulan(d, b), b)
            if daftar:
                self.cb.setCurrentIndex(daftar.index(lama) if lama in daftar else 0)
        self.cb.blockSignals(False)
        self.isi()

    def _geser(self, arah):
        i = self.cb.currentIndex() + arah
        if 0 <= i < self.cb.count():
            self.cb.setCurrentIndex(i)

    def isi(self):
        d, b = self.kt.data, self.cb.currentData()
        self.tv.setRowCount(0)
        if not d or b is None:
            self.p_ren.atur("Rencana —")
            self.p_real.atur("Realisasi —")
            self.p_dev.atur("Deviasi —", "KARTU_2", "REDUP")
            _tinggi_tabel(self.tv)
            return
        m = df.bulan(d, b)
        c_lebih = tema.warna("BAHAYA_LEMBUT")
        for x in m["baris"]:
            r = self.tv.rowCount()
            self.tv.insertRow(r)
            item, judul, kiri = _kiri(x)
            if item:
                nilai = kiri + [angka(x.get("vol")), x.get("sat") or "", angka(x.get("bobot"), 3, False),
                                angka(x["sd_lalu"] or None), angka(x["ini"]), angka(x["sd_ini"] or None),
                                angka(x["persen"], 2, False) if x["sd_ini"] else "",
                                angka(x["thd_bobot"], 3, False) if x["sd_ini"] else ""]
            else:
                nilai = kiri + [""] * 8
            for c, v in enumerate(nilai):
                bg = c_lebih if item and x.get("lebih") and c == 7 else None
                self.tv.setItem(r, c, _sel(v, KOLOM_BL[c][3], tebal=judul, bg=bg))
        self.p_ren.atur(f"Rencana {angka(m['rencana'], 3, False)} %")
        self.p_real.atur(f"Realisasi {angka(m['realisasi'], 3, False)} %")
        dev = m["deviasi"]
        self.p_dev.atur(f"Deviasi {'+' if dev > 0 else ''}{angka(dev, 3, False)} %",
                        "SUKSES_LEMBUT" if dev >= 0 else "BAHAYA_LEMBUT", "SUKSES" if dev >= 0 else "BAHAYA")
        _tinggi_tabel(self.tv)


# ------------------------------------------------------------------ MC-100 (hanya tampil)
KOLOM_MC100 = (("no", "No", 46, "center"), ("uraian", "Item Pekerjaan", 270, "w"), ("sat", "Sat", 50, "center"),
               ("vk", "Kontrak Vol", 80, "e"), ("hk", "Harga Sat.", 100, "e"), ("jk", "Jumlah Kontrak", 118, "e"),
               ("vm", "MC.O Vol", 80, "e"), ("jm", "Jumlah MC.O", 118, "e"), ("v1", "MC.100 Vol", 84, "e"),
               ("j1", "Jumlah MC.100", 118, "e"), ("sl", "Selisih Vol", 80, "e"))


class PanelMC100(_PanelData):
    def __init__(self, konteks, parent=None):
        super().__init__(konteks, parent)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(12)
        atas = ui.baris_polos()
        al = QHBoxLayout(atas)
        al.setContentsMargins(4, 0, 4, 0)
        self.lbl = QLabel("")
        self.lbl.setObjectName("sub")
        al.addWidget(self.lbl, 1)
        self.p_m = ui.Pil("MC-0 —", "KARTU_2", "REDUP")
        self.p_s = ui.Pil("MC-100 —", "SUKSES_LEMBUT", "SUKSES")
        al.addWidget(self.p_m)
        al.addWidget(self.p_s)
        lay.addWidget(atas)
        self.tv = _kartu_tabel(lay, KOLOM_MC100, catatan=(
            "MC-100: volume = realisasi s/d minggu terakhir di Laporan Mingguan, harga = harga MC.O — hanya tampil. "
            "Selisih merah = belum / melebihi volume MC-0."))
        lay.addStretch(1)

    def muat(self):
        d = self.kt.data
        self.tv.setRowCount(0)
        if not d or not (d.get("rab") or {}).get("baris"):
            self.lbl.setText("Belum ada data.")
            _tinggi_tabel(self.tv)
            return
        t = df.tabel_mc100(d)
        for b in t["baris"]:
            r = self.tv.rowCount()
            self.tv.insertRow(r)
            item, judul, kiri = _kiri(b)
            if item:
                nilai = kiri + [b["sat"], angka(b["vol"]), angka(b["harga"], 2), angka(b["jumlah"], 2),
                                angka(b["vol_mc0"]), angka(b["jumlah_mc0"], 2), angka(b["vol100"] or None),
                                angka(b["jumlah100"] or None, 2),
                                (("+" if b["selisih"] > 0 else "") + angka(b["selisih"])) if b["selisih"] else ""]
            else:
                nilai = kiri + [""] * (len(KOLOM_MC100) - 2)
            for c, v in enumerate(nilai):
                fg = tema.warna("BAHAYA") if item and c == 10 and b["selisih"] else None
                self.tv.setItem(r, c, _sel(v, KOLOM_MC100[c][3], tebal=judul, fg=fg,
                                           tip=b.get("uraian", "") if c == 1 else ""))
        _isi_total(self.tv, t, {5: t["kontrak"], 7: t["mc0"], 9: t["mc100"]}, len(KOLOM_MC100), t["ppn_persen"])
        akhir = t["minggu_akhir"]
        self.lbl.setText(f"Realisasi s/d minggu {df.romawi(akhir)}" if akhir else "Belum ada isian Laporan Mingguan.")
        self.p_m.atur(f"MC-0 Rp {angka(t['mc0']['total'], 0)}")
        self.p_s.atur(f"MC-100 Rp {angka(t['mc100']['total'], 0)}")
        _tinggi_tabel(self.tv)
