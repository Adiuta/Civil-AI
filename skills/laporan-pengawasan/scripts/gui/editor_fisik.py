#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Editor data proyek Laporan Fisik (Qt) — semua isi di data_laporan.json, Excel hanya output:
  - PanelKontrak  : data kontrak, kop COVER, pengaturan laporan (tahap yang dibangun, pemeliharaan, harian).
  - PanelRAB      : RAB / MC-0 (no, uraian, satuan, volume, harga diedit di tabel; jumlah & bobot dihitung ulang).
  - PanelJadwal   : time schedule (porsi bobot per minggu tiap item diedit; susun ulang otomatis).
  - WizardProyekFisik : proyek baru dari file RAB (scan -> data kontrak -> output) langsung jadi data proyek.
Perubahan RAB / jadwal / kontrak menandai 'perlu bangun ulang' (Simpan ke Excel -> Bangun Ulang).
"""
import os
import threading

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QDialog,
    QFileDialog,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QSpinBox,
    QStackedWidget,
    QTableWidget,
    QVBoxLayout,
    QWidget,
)

import data_fisik as df

from . import komponen as ui
from . import tema
from .panel_fisik import angka, baca_angka

LANGKAH = (("mc0", "MC-0 (wajib)"), ("kurva", "Kurva S"), ("mingguan", "Laporan Mingguan"),
           ("realpel", "Realisasi Pelaksanaan"), ("bulanan", "Laporan Bulanan"), ("harian", "Laporan Harian"),
           ("mc100", "MC-100"))
KOP = (("kop_dinas", "Kop dinas"), ("kop_kontraktor", "Kop kontraktor"), ("kop_pengawas", "Kop pengawas"))


def _tinggi_tabel(tv, minimal=140):
    h = tv.horizontalHeader().height() + sum(tv.rowHeight(r) for r in range(tv.rowCount())) + 6
    tv.setFixedHeight(max(minimal, h))


def _sel(teks, anchor="w", edit=False, tebal=False, bg=None, fg=None, tip=""):
    it = ui.item_tabel(teks, anchor, warna_fg=fg, warna_bg=bg, tebal=tebal)
    fl = Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable
    if edit:
        fl |= Qt.ItemFlag.ItemIsEditable
    it.setFlags(fl)
    if tip:
        it.setToolTip(tip)
    return it


class _PanelData(QWidget):
    """Dasar panel editor: simpan langsung ke data proyek lalu beri tahu app (berubah)."""
    berubah = Signal()

    def __init__(self, konteks, parent=None):
        super().__init__(parent)
        self.setObjectName("transparan")
        self.kt = konteks

    def _simpan(self):
        try:
            self.kt.simpan(jeda_cadangan=10)
        except OSError as e:
            ui.galat(self, "Simpan data proyek", f"Gagal menyimpan data proyek:\n{e}")
        self.berubah.emit()


# ------------------------------------------------------------------ data kontrak & pengaturan
class FormKontrak(QWidget):
    """Grid isian data kontrak (3 kolom grup) — dipakai panel & wizard."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("transparan")
        gl = QGridLayout(self)
        gl.setContentsMargins(0, 0, 0, 0)
        gl.setSpacing(12)
        self.ed = {}
        for j, (judul, isian) in enumerate(df.KONTRAK):
            g = ui.Grup(judul)
            for key, lb in isian:
                lab = QLabel(lb + (" (dd/mm/yyyy)" if key in ("tglspk", "tglspmk") else ""))
                lab.setObjectName("kecil")
                e = QLineEdit()
                self.ed[key] = e
                g.lay_isi.addWidget(lab)
                g.lay_isi.addWidget(e)
            g.lay_isi.addStretch(1)
            gl.addWidget(g, 0, j)
            gl.setColumnStretch(j, 1)

    def isi(self, kontrak):
        for key, e in self.ed.items():
            e.blockSignals(True)
            e.setText(df.teks_kontrak(key, (kontrak or {}).get(key)))
            e.blockSignals(False)

    def nilai(self):
        return {k: e.text().strip() for k, e in self.ed.items()}


class PanelKontrak(_PanelData):
    def __init__(self, konteks, parent=None):
        super().__init__(konteks, parent)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(14)
        bar = ui.Kartu()
        bl = QHBoxLayout(bar)
        bl.setContentsMargins(18, 10, 18, 10)
        ket = QLabel("Data kontrak dipakai di Database, COVER & tanda tangan semua laporan. Tanggal SPK & waktu "
                     "pelaksanaan menentukan minggu jadwal.")
        ket.setObjectName("sub")
        ket.setWordWrap(True)
        bl.addWidget(ket, 1)
        bl.addWidget(ui.buat_tombol("Muat dari File Kontrak…", self._muat_file, gaya="lembut"))
        lay.addWidget(bar)
        self.form = FormKontrak()
        for key, e in self.form.ed.items():
            e.editingFinished.connect(lambda k=key: self._ubah(k))
        lay.addWidget(self.form)

        bawah = QHBoxLayout()
        bawah.setSpacing(12)
        g_kop = ui.Grup("Kop COVER (gambar dari PC)", catatan="Hanya path gambar yang disimpan (file tidak disalin). "
                                                            "Kosong = nama dari data kontrak.")
        self.ed_kop = {}
        for key, lb in KOP:
            r = QHBoxLayout()
            lab = QLabel(lb)
            lab.setFixedWidth(110)
            e = QLineEdit()
            e.setReadOnly(True)
            self.ed_kop[key] = e
            r.addWidget(lab)
            r.addWidget(e, 1)
            r.addWidget(ui.buat_tombol("Pilih…", lambda _=False, k=key: self._pilih_kop(k), gaya="lembut"))
            r.addWidget(ui.buat_tombol("Hapus", lambda _=False, k=key: self._set_kop(k, ""), gaya="bahaya"))
            g_kop.lay_isi.addLayout(r)
        bawah.addWidget(g_kop, 3)

        g_set = ui.Grup("Pengaturan laporan (bangun ulang Excel)")
        g_set.lay_isi.addWidget(QLabel("Tahap yang dibuat:"))
        grid = QGridLayout()
        self.cb_lk = {}
        for i, (k, lb) in enumerate(LANGKAH):
            cb = QCheckBox(lb)
            cb.setEnabled(k != "mc0")
            cb.toggled.connect(lambda _v, kk=k: self._ubah_langkah(kk))
            self.cb_lk[k] = cb
            grid.addWidget(cb, i // 2, i % 2)
        g_set.lay_isi.addLayout(grid)
        r = QHBoxLayout()
        r.addWidget(QLabel("Masa pemeliharaan (hari)"))
        self.sp_pel = QSpinBox()
        self.sp_pel.setRange(0, 3650)
        self.sp_pel.editingFinished.connect(self._ubah_pel)
        r.addWidget(self.sp_pel)
        r.addStretch(1)
        g_set.lay_isi.addLayout(r)
        for key, lb, tip in (("minggu", "Harian: minggu ke-", "mis. semua · terakhir · 3 · 1-4"),
                             ("libur", "Harian: hari libur", "yyyy-mm-dd=keterangan; dipisah ;"),
                             ("ahsp", "Harian: file AHSP", "workbook AHSP untuk tenaga/bahan (opsional)")):
            r = QHBoxLayout()
            lab = QLabel(lb)
            lab.setFixedWidth(130)
            e = QLineEdit()
            e.setPlaceholderText(tip)
            e.editingFinished.connect(lambda k=key: self._ubah_harian(k))
            setattr(self, f"ed_h_{key}", e)
            r.addWidget(lab)
            r.addWidget(e, 1)
            g_set.lay_isi.addLayout(r)
        bawah.addWidget(g_set, 2)
        lay.addLayout(bawah)
        lay.addStretch(1)
        self._mengisi = False

    def muat(self):
        d = self.kt.data
        self.setEnabled(d is not None)
        if d is None:
            self.form.isi({})
            return
        self._mengisi = True
        self.form.isi(d.get("kontrak"))
        for key, e in self.ed_kop.items():
            e.setText((d.get("kop") or {}).get(key, ""))
        lk = set(d.get("langkah") or [])
        for k, cb in self.cb_lk.items():
            cb.setChecked(k == "mc0" or k in lk)
        self.sp_pel.setValue(int((d.get("jadwal") or {}).get("pemeliharaan", 180) or 0))
        h = d.get("harian") or {}
        for key in ("minggu", "libur", "ahsp"):
            getattr(self, f"ed_h_{key}").setText(str(h.get(key) or ""))
        self._mengisi = False

    def _ubah(self, key):
        d = self.kt.data
        if d is None or self._mengisi:
            return
        e = self.form.ed[key]
        try:
            minggu_berubah = df.set_kontrak(d, key, e.text())
        except ValueError as ex:
            ui.peringatan(self, "Data Kontrak", str(ex))
            e.setText(df.teks_kontrak(key, (d.get("kontrak") or {}).get(key)))
            return
        e.setText(df.teks_kontrak(key, (d.get("kontrak") or {}).get(key)))
        if minggu_berubah:
            n = len(d["jadwal"]["minggu"])
            if ui.tanya_ya_tidak(self, "Jadwal", f"Minggu pelaksanaan sekarang {n} minggu.\n\nSusun ulang jadwal "
                                                 "(time schedule) otomatis? Volume mingguan yang sudah diisi tetap."):
                df.susun_ulang_jadwal(d)
        self._simpan()

    def _muat_file(self):
        d = self.kt.data
        if d is None:
            return
        p, _ = QFileDialog.getOpenFileName(self, "Pilih file Excel data kontrak", "", "Excel (*.xlsx *.xlsm)")
        if not p:
            return
        import laporan_lengkap as ll
        try:
            isi = ll.baca_data_kontrak(p)
        except Exception as e:  # noqa: BLE001
            ui.galat(self, "Data Kontrak", f"Tidak bisa membaca data kontrak:\n{e}")
            return
        n, minggu = 0, False
        for key, v in isi.items():
            if key in self.form.ed and v not in (None, ""):
                try:
                    minggu = df.set_kontrak(d, key, ll.teks_kontrak(key, v)) or minggu
                    n += 1
                except ValueError:
                    pass
        if minggu and ui.tanya_ya_tidak(self, "Jadwal", "Minggu pelaksanaan berubah. Susun ulang jadwal otomatis?"):
            df.susun_ulang_jadwal(d)
        self.muat()
        self._simpan()
        ui.info(self, "Data Kontrak", f"{n} isian terisi dari file itu." if n else "Tidak ada isian yang dikenali.")

    def _pilih_kop(self, key):
        p, _ = QFileDialog.getOpenFileName(self, "Pilih gambar kop", "", "Gambar (*.png *.jpg *.jpeg)")
        if p:
            self._set_kop(key, os.path.normpath(p))

    def _set_kop(self, key, path):
        d = self.kt.data
        if d is None:
            return
        kop = d.setdefault("kop", {})
        if kop.get(key, "") == path:
            return
        if path:
            kop[key] = path
        else:
            kop.pop(key, None)
        self.ed_kop[key].setText(path)
        df.tandai_edit(d, struktur=True)
        self._simpan()

    def _ubah_langkah(self, _k):
        d = self.kt.data
        if d is None or self._mengisi:
            return
        d["langkah"] = [k for k, _ in LANGKAH if self.cb_lk[k].isChecked()]
        self._simpan()

    def _ubah_pel(self):
        d = self.kt.data
        if d is None or self._mengisi:
            return
        j = d.setdefault("jadwal", {})
        if int(j.get("pemeliharaan", 180) or 0) != self.sp_pel.value():
            j["pemeliharaan"] = self.sp_pel.value()
            df.tandai_edit(d, struktur=True)
            self._simpan()

    def _ubah_harian(self, key):
        d = self.kt.data
        if d is None or self._mengisi:
            return
        h = d.setdefault("harian", {})
        v = getattr(self, f"ed_h_{key}").text().strip()
        if str(h.get(key) or "") != v:
            h[key] = v
            self._simpan()


# ------------------------------------------------------------------ RAB / MC-0
KOLOM_RAB = (("no", "No", 52, "center"), ("uraian", "Uraian Pekerjaan", 320, "w"), ("sat", "Sat", 56, "center"),
             ("vol", "Volume ✎", 90, "e"), ("harga", "Harga Satuan ✎", 120, "e"), ("jumlah", "Jumlah Harga", 130, "e"),
             ("bobot", "Bobot %", 74, "e"), ("status", "Analisa", 96, "w"), ("ket", "Keterangan", 200, "w"))
LABEL_STATUS = {"analisa": "ada", "ahsp": "AHSP bawaan", "tanpa": "BELUM ADA", "rusak": "RUSAK"}
EDIT_RAB = {0: "no", 1: "uraian", 2: "sat", 3: "vol", 4: "harga"}


class PanelRAB(_PanelData):
    def __init__(self, konteks, parent=None):
        super().__init__(konteks, parent)
        self._mengisi = False
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(12)
        atas = ui.Kartu()
        al = QHBoxLayout(atas)
        al.setContentsMargins(18, 10, 18, 10)
        al.setSpacing(8)
        self.p_rc = ui.Pil("Real cost —", "AKSEN_LEMBUT", "AKSEN")
        self.p_tot = ui.Pil("Total —", "SUKSES_LEMBUT", "SUKSES")
        self.p_kuning = ui.Pil("—")
        self.lbl = QLabel("")
        self.lbl.setObjectName("sub")
        al.addWidget(self.lbl, 1)
        for p in (self.p_kuning, self.p_rc, self.p_tot):
            al.addWidget(p)
        lay.addWidget(atas)
        k = ui.Kartu()
        kl = QVBoxLayout(k)
        kl.setContentsMargins(12, 12, 12, 12)
        self.tv = QTableWidget()
        ui.atur_tabel(self.tv, KOLOM_RAB, stretch_kol=("uraian",), baris_tinggi=30)
        self.tv.setEditTriggers(QAbstractItemView.EditTrigger.DoubleClicked |
                                QAbstractItemView.EditTrigger.EditKeyPressed |
                                QAbstractItemView.EditTrigger.AnyKeyPressed)
        self.tv.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectItems)
        self.tv.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.tv.itemChanged.connect(self._ubah)
        kl.addWidget(self.tv)
        cat = QLabel("Klik 2× / ketik di No, Uraian, Sat, Volume, Harga Satuan. Jumlah & bobot dihitung ulang, bobot "
                     "jadwal ikut. Baris KUNING = belum ada analisa / rujukan rusak / jumlah RAB asli tidak sesuai. "
                     "Perubahan RAB perlu 'Bangun Ulang Excel'.")
        cat.setObjectName("kecil")
        cat.setWordWrap(True)
        kl.addWidget(cat)
        lay.addWidget(k)
        lay.addStretch(1)

    def muat(self):
        import baca_rab as br
        d = self.kt.data
        self._mengisi = True
        self.tv.setRowCount(0)
        if not d or not (d.get("rab") or {}).get("baris"):
            self._mengisi = False
            self.lbl.setText("RAB belum ada di data proyek.")
            _tinggi_tabel(self.tv)
            return
        item_p = df.item_pekerjaan(d)
        bobot_iter = iter([x.get("bobot") for x in item_p])
        c_kuning = "#5C4813" if tema.apakah_gelap() else "#FFF2CC"
        n_kuning = 0
        for b in d["rab"]["baris"]:
            r = self.tv.rowCount()
            self.tv.insertRow(r)
            item = b["jenis"] in ("item", "subitem")
            judul = b["jenis"] in ("grup", "subgrup")
            kuning = br.perlu_peringatan(b)
            n_kuning += 1 if kuning else 0
            bg = c_kuning if kuning else None
            bobot = next(bobot_iter, None) if item else None
            vals = [b.get("no") or "", ("    – " if b["jenis"] == "subitem" else "") + (b.get("uraian") or ""),
                    b.get("sat") or "", angka(b.get("vol")) if item else "",
                    angka(b.get("harga"), 2) if item else "", angka(b.get("jumlah"), 2) if item else "",
                    angka(bobot, 3, False) if item and bobot is not None else "",
                    LABEL_STATUS.get(b.get("status"), "") if item else "", b.get("ket") or ""]
            for c, v in enumerate(vals):
                bisa = c in EDIT_RAB and (item or c in (0, 1)) and b["jenis"] != "kosong"
                self.tv.setItem(r, c, _sel(v, KOLOM_RAB[c][3], edit=bisa, tebal=judul, bg=bg))
        self._mengisi = False
        rc, ppn, tot = df.nilai_rab(d)
        self.p_rc.atur(f"Real cost Rp {angka(rc, 2, False)}")
        self.p_tot.atur(f"Total + PPN {round(ppn * 100):g}% Rp {angka(tot, 2, False)}")
        self.p_kuning.atur(f"KUNING {n_kuning}", "PERINGATAN_LEMBUT" if n_kuning else "KARTU_2",
                           "PERINGATAN" if n_kuning else "REDUP")
        self.lbl.setText(f"Sheet sumber '{d['rab'].get('sheet', '')}' · {len(item_p)} item")
        _tinggi_tabel(self.tv)

    def _ubah(self, it):
        if self._mengisi or it.column() not in EDIT_RAB:
            return
        d, r, kol = self.kt.data, it.row(), it.column()
        kunci = EDIT_RAB[kol]
        teks = it.text().strip().lstrip("–").strip() if kunci == "uraian" else it.text().strip()
        try:
            if kunci in ("vol", "harga"):
                v = baca_angka(teks)
                if v is not None and v < 0:
                    raise ValueError
            else:
                v = " ".join(teks.split())
                if kunci == "uraian" and not v:
                    raise ValueError
        except ValueError:
            ui.peringatan(self, "RAB", f"Isian '{it.text()}' tidak benar.")
            self.muat()
            return
        df.ubah_rab(d, r, {kunci: v})
        self.muat()
        self.tv.setCurrentCell(min(r + 1, self.tv.rowCount() - 1), kol)
        self._simpan()


# ------------------------------------------------------------------ jadwal (time schedule)
class PanelJadwal(_PanelData):
    K0 = 4  # kolom minggu pertama

    def __init__(self, konteks, parent=None):
        super().__init__(konteks, parent)
        self._mengisi = False
        self._baris = []
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(12)
        atas = ui.Kartu()
        al = QHBoxLayout(atas)
        al.setContentsMargins(18, 10, 18, 10)
        al.setSpacing(8)
        self.lbl = QLabel("")
        self.lbl.setObjectName("sub")
        self.lbl.setWordWrap(True)
        al.addWidget(self.lbl, 1)
        self.p_cek = ui.Pil("—")
        al.addWidget(self.p_cek)
        self.b_susun = ui.buat_tombol("Susun Ulang Otomatis", self._susun, gaya="lembut")
        al.addWidget(self.b_susun)
        lay.addWidget(atas)
        k = ui.Kartu()
        kl = QVBoxLayout(k)
        kl.setContentsMargins(12, 12, 12, 12)
        self.tv = QTableWidget()
        self.tv.setEditTriggers(QAbstractItemView.EditTrigger.DoubleClicked |
                                QAbstractItemView.EditTrigger.EditKeyPressed |
                                QAbstractItemView.EditTrigger.AnyKeyPressed)
        self.tv.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.tv.itemChanged.connect(self._ubah)
        kl.addWidget(self.tv)
        cat = QLabel("Isi bobot rencana (%) tiap item per minggu; jumlah satu baris harus = bobot item (Σ merah bila "
                     "belum). Kurva S rencana di tab Kurva S ikut berubah. Perubahan jadwal perlu 'Bangun Ulang Excel'.")
        cat.setObjectName("kecil")
        cat.setWordWrap(True)
        kl.addWidget(cat)
        lay.addWidget(k)
        lay.addStretch(1)

    def muat(self):
        d = self.kt.data
        self._mengisi = True
        self.tv.clear()
        self.tv.setRowCount(0)
        self._baris = []
        nomor = df.nomor_minggu(d) if d else []
        kol = [("no", "No", 46, "center"), ("uraian", "Uraian Pekerjaan", 280, "w"), ("bobot", "Bobot", 68, "e"),
               ("sum", "Σ", 68, "e")] + [(f"w{w}", df.romawi(w), 64, "e") for w in nomor]
        ui.atur_tabel(self.tv, kol, stretch_kol=(), baris_tinggi=28)
        self.tv.setColumnWidth(1, 300)
        self.tv.setEditTriggers(QAbstractItemView.EditTrigger.DoubleClicked |
                                QAbstractItemView.EditTrigger.EditKeyPressed |
                                QAbstractItemView.EditTrigger.AnyKeyPressed)
        self.tv.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectItems)
        self.b_susun.setEnabled(bool(d and nomor))
        if not d or not nomor:
            self._mengisi = False
            self.lbl.setText("Minggu jadwal belum ada: isi Tanggal SPK & Waktu pelaksanaan di tab Data Kontrak.")
            self.p_cek.atur("—", "KARTU_2", "REDUP")
            _tinggi_tabel(self.tv)
            return
        for c, w in enumerate(nomor):
            hi = self.tv.horizontalHeaderItem(self.K0 + c)
            if hi is not None:
                hi.setToolTip(df.label_minggu(d, w))
        c_edit, c_salah = tema.warna("AKSEN_LEMBUT"), tema.warna("BAHAYA_LEMBUT")
        n_salah = 0
        for i, x in enumerate(d.get("pekerjaan") or []):
            r = self.tv.rowCount()
            self.tv.insertRow(r)
            self._baris.append(i)
            item = x["jenis"] in ("item", "subitem")
            judul = x["jenis"] in ("grup", "subgrup")
            ur = ("    – " if x["jenis"] == "subitem" else "") + (x.get("uraian") or "")
            self.tv.setItem(r, 0, _sel(x.get("no") if x["jenis"] != "subitem" else "", "center", tebal=judul))
            self.tv.setItem(r, 1, _sel(ur, "w", tebal=judul, tip=x.get("uraian") or ""))
            if not item:
                for c in range(2, self.K0 + len(nomor)):
                    self.tv.setItem(r, c, _sel(""))
                continue
            sel = df.selisih_porsi(x)
            salah = abs(sel) > 0.0005
            n_salah += 1 if salah else 0
            self.tv.setItem(r, 2, _sel(angka(x.get("bobot"), 3, False), "e"))
            jml = sum(float(v) for v in (x.get("porsi") or {}).values())
            self.tv.setItem(r, 3, _sel(angka(jml, 3, False), "e", bg=c_salah if salah else None,
                                       tip=f"selisih {angka(sel, 3, False)}" if salah else ""))
            for c, w in enumerate(nomor):
                v = (x.get("porsi") or {}).get(str(w))
                self.tv.setItem(r, self.K0 + c, _sel(angka(v, 3, False) if v else "", "e", edit=True,
                                                     bg=c_edit if v else None))
        # baris rencana
        per, kum = df.rencana(d)
        for jdl, isi in (("RENCANA / MINGGU", per), ("KUMULATIF", kum)):
            r = self.tv.rowCount()
            self.tv.insertRow(r)
            self._baris.append(None)
            self.tv.setItem(r, 0, _sel(""))
            self.tv.setItem(r, 1, _sel(jdl, "w", tebal=True))
            self.tv.setItem(r, 2, _sel(""))
            self.tv.setItem(r, 3, _sel(angka(sum(per), 3, False) if jdl.startswith("RENCANA") else "", "e", tebal=True))
            for c, v in enumerate(isi):
                self.tv.setItem(r, self.K0 + c, _sel(angka(v, 3, False), "e", tebal=True))
        self._mengisi = False
        mg = d["jadwal"]["minggu"]
        self.lbl.setText(f"{len(nomor)} minggu · {df.teks_kontrak('tglspk', mg[0][1])} s/d "
                         f"{df.teks_kontrak('tglspk', mg[-1][2])} · rencana kumulatif akhir "
                         f"{angka(kum[-1] if kum else 0, 3, False)} %")
        self.p_cek.atur(f"{n_salah} item Σ ≠ bobot" if n_salah else "Σ semua item = bobot",
                        "BAHAYA_LEMBUT" if n_salah else "SUKSES_LEMBUT", "BAHAYA" if n_salah else "SUKSES")
        _tinggi_tabel(self.tv)

    def _ubah(self, it):
        if self._mengisi or it.column() < self.K0:
            return
        d, r, kol = self.kt.data, it.row(), it.column()
        i = self._baris[r] if r < len(self._baris) else None
        if i is None:
            return
        w = df.nomor_minggu(d)[kol - self.K0]
        try:
            v = baca_angka(it.text())
            if v is not None and v < 0:
                raise ValueError
        except ValueError:
            ui.peringatan(self, "Jadwal", f"'{it.text()}' bukan angka bobot.")
            self.muat()
            return
        df.set_porsi(d, i, w, v)
        self.muat()
        self.tv.setCurrentCell(r, kol)
        self._simpan()

    def _susun(self):
        d = self.kt.data
        if not d or not ui.tanya_ya_tidak(self, "Susun Ulang Jadwal",
                                          "Jadwal semua item disusun ulang otomatis (pola kurva S bawaan); isian "
                                          "jadwal manual hilang. Volume mingguan tetap. Lanjutkan?"):
            return
        df.susun_ulang_jadwal(d)
        self.muat()
        self._simpan()


# ------------------------------------------------------------------ wizard proyek baru dari RAB
class WizardProyekFisik(QDialog):
    """Proyek baru: 1. nama & scan RAB  2. data kontrak  3. output & tahap. self.hasil = dict atau None."""
    _sig_daftar = Signal(object, str)
    _sig_rab = Signal(object, str)

    def __init__(self, app, kontrak_awal=None, parent=None):
        super().__init__(parent or app)
        self.app = app
        self.rab = None
        self.kelompok = None
        self.hasil = None
        self.kosong = False
        ui.pasang_ikon(self)
        self.setWindowTitle("Proyek Laporan Fisik Baru")
        self.resize(1080, 760)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(20, 18, 20, 16)
        lay.setSpacing(12)
        self.lbl_langkah = QLabel("")
        self.lbl_langkah.setStyleSheet("font-size: 17px; font-weight: 700;")
        lay.addWidget(self.lbl_langkah)
        self.st = QStackedWidget()
        lay.addWidget(self.st, 1)

        # 1. nama & RAB
        p1 = QWidget()
        l1 = QVBoxLayout(p1)
        l1.setContentsMargins(0, 0, 0, 0)
        l1.setSpacing(10)
        g = ui.Kartu()
        gl = QGridLayout(g)
        gl.setContentsMargins(16, 14, 16, 14)
        gl.setSpacing(8)
        self.e_nama = QLineEdit()
        self.e_rab = QLineEdit()
        self.e_ana = QLineEdit()
        for r, (lb, e, tombol, ket) in enumerate((
                ("Nama proyek", self.e_nama, None, "Nama di daftar proyek & nama file Excel hasil"),
                ("File RAB", self.e_rab, True, "RAB kontraktor (boleh berisi sheet REKAP ANALISA & analisa)"),
                ("File analisa (opsional)", self.e_ana, True,
                 "RAB perencanaan / AHSP; kosong = AHSP SE 30/2025 bawaan"))):
            lab = QLabel(lb)
            lab.setStyleSheet("font-weight: 600;")
            gl.addWidget(lab, r * 2, 0)
            gl.addWidget(e, r * 2, 1)
            if tombol:
                gl.addWidget(ui.buat_tombol("Pilih…", lambda _=False, ed=e: self._pilih(ed)), r * 2, 2)
            k_ = QLabel(ket)
            k_.setObjectName("kecil")
            gl.addWidget(k_, r * 2 + 1, 1, 1, 2)
        gl.setColumnStretch(1, 1)
        l1.addWidget(g)
        bb = QHBoxLayout()
        self.b_scan = ui.buat_tombol("Scan RAB", self.scan, gaya="aksi")
        self.l_scan = QLabel("Pilih file RAB lalu klik Scan RAB (pilih sheet RAB yang dipakai).")
        self.l_scan.setObjectName("sub")
        self.l_scan.setWordWrap(True)
        bb.addWidget(self.b_scan)
        bb.addWidget(self.l_scan, 1)
        l1.addLayout(bb)
        self.tv = QTableWidget()
        ui.atur_tabel(self.tv, KOLOM_RAB[:3] + (("vol", "Volume", 90, "e"), ("harga", "Harga Satuan", 120, "e"),
                                                 KOLOM_RAB[7]), stretch_kol=("uraian",), baris_tinggi=26)
        l1.addWidget(self.tv, 1)
        self.st.addWidget(p1)

        # 2. data kontrak
        p2 = ui.ScrollHalaman()
        p2.lay.setContentsMargins(0, 0, 4, 0)
        r2 = QHBoxLayout()
        k2 = QLabel("Tanggal SPK & Waktu pelaksanaan wajib (menentukan minggu jadwal). Kegiatan / pekerjaan / lokasi "
                    "terisi dari kop RAB bila ada.")
        k2.setObjectName("sub")
        k2.setWordWrap(True)
        r2.addWidget(k2, 1)
        r2.addWidget(ui.buat_tombol("Muat dari File Kontrak…", self._muat_kontrak, gaya="lembut"))
        if kontrak_awal:
            r2.addWidget(ui.buat_tombol("Salin dari Proyek Aktif", lambda: self._isi_kontrak(kontrak_awal),
                                        gaya="lembut"))
        p2.lay.addLayout(r2)
        self.form = FormKontrak()
        p2.lay.addWidget(self.form)
        p2.lay.addStretch(1)
        self.st.addWidget(p2)

        # 3. output & tahap
        p3 = QWidget()
        l3 = QVBoxLayout(p3)
        l3.setContentsMargins(0, 0, 0, 0)
        l3.setSpacing(12)
        g3 = ui.Grup("File Excel hasil (output)")
        r3 = QHBoxLayout()
        self.e_out = QLineEdit()
        r3.addWidget(QLabel("Folder"))
        r3.addWidget(self.e_out, 1)
        r3.addWidget(ui.buat_tombol("Pilih…", self._pilih_out))
        g3.lay_isi.addLayout(r3)
        self.l_out = QLabel("")
        self.l_out.setObjectName("kecil")
        g3.lay_isi.addWidget(self.l_out)
        l3.addWidget(g3)
        g4 = ui.Grup("Tahap laporan yang dibuat")
        grid = QGridLayout()
        self.cb_lk = {}
        for i, (k, lb) in enumerate(LANGKAH):
            cb = QCheckBox(lb)
            cb.setChecked(k in ("mc0", "kurva", "mingguan"))
            cb.setEnabled(k != "mc0")
            self.cb_lk[k] = cb
            grid.addWidget(cb, i // 3, i % 3)
        g4.lay_isi.addLayout(grid)
        self.cb_bangun = QCheckBox("Buat file Excel sekarang (bisa beberapa menit; bisa juga nanti lewat "
                                   "'Bangun Ulang Excel')")
        self.cb_bangun.setChecked(True)
        g4.lay_isi.addWidget(self.cb_bangun)
        l3.addWidget(g4)
        k3 = QLabel("Jadwal (time schedule) disusun otomatis dari RAB & bisa diubah di tab Jadwal. Volume mingguan "
                    "diisi di tab Laporan Mingguan. Semua isi tersimpan di aplikasi; Excel hanya hasil.")
        k3.setObjectName("sub")
        k3.setWordWrap(True)
        l3.addWidget(k3)
        l3.addStretch(1)
        self.st.addWidget(p3)
        self.e_out.textChanged.connect(self._label_out)
        self.e_nama.textChanged.connect(self._label_out)

        bawah = QHBoxLayout()
        self.b_kosong = ui.buat_tombol("Proyek Kosong (tanpa RAB)", self._proyek_kosong)
        self.b_kosong.setToolTip("Buat proyek tanpa data; isi nanti dari 'Ambil dari Excel' atau menu lama.")
        bawah.addWidget(self.b_kosong)
        bawah.addStretch(1)
        self.b_batal = ui.buat_tombol("Batal", self.reject)
        self.b_kembali = ui.buat_tombol("‹ Kembali", lambda: self._ke(self.st.currentIndex() - 1))
        self.b_lanjut = ui.buat_tombol("Lanjut ›", self._lanjut, gaya="aksi")
        for b in (self.b_batal, self.b_kembali, self.b_lanjut):
            bawah.addWidget(b)
        lay.addLayout(bawah)
        self._sig_daftar.connect(self._on_daftar)
        self._sig_rab.connect(self._on_rab)
        self._ke(0)

    # -- navigasi
    def _ke(self, i):
        i = max(0, min(i, 2))
        self.st.setCurrentIndex(i)
        self.lbl_langkah.setText(("1. Nama Proyek & Scan RAB", "2. Data Kontrak", "3. Output & Tahap Laporan")[i])
        self.b_kembali.setEnabled(i > 0)
        self.b_kosong.setVisible(i == 0)
        self.b_lanjut.setText("Buat Proyek ✓" if i == 2 else "Lanjut ›")
        if i == 2:
            self._label_out()

    def _lanjut(self):
        i = self.st.currentIndex()
        if i == 0:
            if not self.e_nama.text().strip():
                ui.peringatan(self, self.windowTitle(), "Isi nama proyek.")
                return
            if not self.rab:
                ui.peringatan(self, self.windowTitle(), "Scan RAB dulu (atau pilih 'Proyek Kosong').")
                return
            if not self.e_out.text().strip():
                self.e_out.setText(os.path.dirname(self.e_rab.text().strip()))
            self._ke(1)
        elif i == 1:
            k = self.form.nilai()
            if not (k.get("tglspk") or k.get("tglspmk")) or not k.get("waktu"):
                if not ui.tanya_ya_tidak(self, self.windowTitle(), "Tanggal SPK / waktu pelaksanaan belum diisi: "
                                                                   "jadwal belum bisa disusun. Lanjutkan saja?"):
                    return
            self._ke(2)
        else:
            self._selesai()

    def _nama_file(self):
        nama = " ".join(self.e_nama.text().split()) or "Proyek"
        return f"Laporan Fisik {nama}.xlsx".replace("/", "-").replace("\\", "-")

    def _label_out(self):
        out = self.e_out.text().strip()
        self.l_out.setText(f"Hasil: {os.path.join(out, self._nama_file())}" if out else "Pilih folder hasil.")

    def _pilih(self, ed):
        p, _ = QFileDialog.getOpenFileName(self, "Pilih file", "", "Excel (*.xlsx *.xlsm)")
        if p:
            ed.setText(os.path.normpath(p))
            if ed is self.e_rab:
                self.rab = None
                self.tv.setRowCount(0)
                if not self.e_nama.text().strip():
                    self.e_nama.setText(os.path.splitext(os.path.basename(p))[0][:60])

    def _pilih_out(self):
        p = QFileDialog.getExistingDirectory(self, "Pilih folder hasil", self.e_out.text().strip())
        if p:
            self.e_out.setText(os.path.normpath(p))

    # -- scan RAB (thread)
    def scan(self):
        path = self.e_rab.text().strip()
        if not os.path.isfile(path):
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

    def _on_daftar(self, daftar, err):
        from .dialog_fisik import PilihSheet
        self.b_scan.setEnabled(True)
        if err:
            ui.galat(self, "Scan RAB", err)
            return
        dlg = PilihSheet(self, os.path.basename(self.e_rab.text().strip()), daftar)
        if dlg.exec() != QDialog.DialogCode.Accepted or not dlg.hasil:
            self.l_scan.setText("Scan dibatalkan: sheet RAB belum dipilih.")
            return
        self.kelompok = dlg.kelompok
        path, sheet, ana = self.e_rab.text().strip(), dlg.hasil, self.e_ana.text().strip()
        self.b_scan.setEnabled(False)
        self.l_scan.setText(f"Membaca sheet '{sheet}'…")
        skill_dir = self.app.skill_dir

        def kerja():
            try:
                import ahsp_ck as ck
                import baca_rab as br
                rab = br.baca(path, sheet=sheet, kelompok=self.kelompok, ikut_sembunyi=True)
                if not rab["ada_sheet_analisa"]:
                    data = ck.muat(ana) if ana and os.path.exists(ana) else ck.muat(
                        os.path.join(skill_dir, "template", "ahsp_ck_2025.json"))
                    rab = br.baca(path, data, sheet=sheet, kelompok=self.kelompok, ikut_sembunyi=True)
                if ana and os.path.exists(ana):
                    import analisa_sheet as an
                    an.hubungkan_perencanaan(rab, ana, log=lambda *_: None)
                self._sig_rab.emit(rab, "")
            except BaseException as e:  # noqa: BLE001
                self._sig_rab.emit(None, str(e))
        threading.Thread(target=kerja, daemon=True).start()

    def _on_rab(self, rab, err):
        import baca_rab as br
        self.b_scan.setEnabled(True)
        if err:
            self.l_scan.setText("Gagal membaca RAB.")
            ui.galat(self, "Scan RAB", err)
            return
        self.rab = rab
        self.tv.setRowCount(0)
        c_kuning = "#5C4813" if tema.apakah_gelap() else "#FFF2CC"
        for b in rab["baris"]:
            r = self.tv.rowCount()
            self.tv.insertRow(r)
            item = b["jenis"] in ("item", "subitem")
            bg = c_kuning if br.perlu_peringatan(b) else None
            vals = [b.get("no") or "", ("    – " if b["jenis"] == "subitem" else "") + (b.get("uraian") or ""),
                    b.get("sat") or "", angka(b.get("vol")) if item else "", angka(b.get("harga"), 2) if item else "",
                    LABEL_STATUS.get(b.get("status"), "") if item else ""]
            for c, v in enumerate(vals):
                self.tv.setItem(r, c, _sel(v, ("center", "w", "center", "e", "e", "w")[c],
                                           tebal=b["jenis"] in ("grup", "subgrup"), bg=bg))
        n, hit, kuning = br.ringkas(rab)
        self.l_scan.setText(f"Sheet '{rab['sheet']}': {n} item — "
                            + ", ".join(f"{LABEL_STATUS.get(k, k)} {v}" for k, v in sorted(hit.items()))
                            + f"; KUNING {len(kuning)} (bisa dikoreksi nanti di tab RAB / MC-0)")
        info = {k: v for k, v in (rab.get("info") or {}).items() if v not in (None, "")}
        for key, v in info.items():
            e = self.form.ed.get(key)
            if e is not None and not e.text().strip():
                e.setText(df.teks_kontrak(key, v))

    # -- kontrak
    def _isi_kontrak(self, kontrak):
        for key, e in self.form.ed.items():
            v = (kontrak or {}).get(key)
            if v not in (None, ""):
                e.setText(df.teks_kontrak(key, v))

    def _muat_kontrak(self):
        p, _ = QFileDialog.getOpenFileName(self, "Pilih file Excel data kontrak", "", "Excel (*.xlsx *.xlsm)")
        if not p:
            return
        import laporan_lengkap as ll
        try:
            isi = ll.baca_data_kontrak(p)
        except Exception as e:  # noqa: BLE001
            ui.galat(self, "Data Kontrak", f"Tidak bisa membaca data kontrak:\n{e}")
            return
        self._isi_kontrak(isi)

    # -- selesai
    def _proyek_kosong(self):
        if not self.e_nama.text().strip():
            ui.peringatan(self, self.windowTitle(), "Isi nama proyek.")
            return
        self.kosong = True
        self.hasil = {"nama": " ".join(self.e_nama.text().split())}
        self.accept()

    def _selesai(self):
        out = self.e_out.text().strip()
        if not out:
            ui.peringatan(self, self.windowTitle(), "Pilih folder hasil.")
            return
        kontrak = {}
        import jadwal as jd
        for key, teks in self.form.nilai().items():
            if not teks:
                continue
            if key in ("tglspk", "tglspmk"):
                t = jd.ke_tanggal(teks)
                if not t:
                    ui.peringatan(self, self.windowTitle(), f"Tanggal '{teks}' tidak terbaca (pakai dd/mm/yyyy).")
                    self._ke(1)
                    return
                kontrak[key] = t.isoformat()
            else:
                kontrak[key] = teks
        self.hasil = {"nama": " ".join(self.e_nama.text().split()), "rab": self.rab, "kontrak": kontrak,
                      "output": os.path.join(out, self._nama_file()),
                      "langkah": [k for k, _ in LANGKAH if self.cb_lk[k].isChecked()],
                      "bangun": self.cb_bangun.isChecked()}
        self.accept()
