#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Editor Laporan Harian (Qt): pilih minggu & hari -> tabel Pekerjaan hari ini (uraian, volume, satuan), Tenaga
(jenis, jumlah), Bahan didatangkan (nama, jumlah, satuan), Alat (nama, jumlah, satuan) + Cuaca — semua sel bisa
diedit, baris bisa ditambah / dihapus. Isian awal = hasil 'Susun Harian' (volume Mingguan dibagi ke hari kerja,
tenaga AHSP, bahan H-1, alat); hari yang diedit ditandai & dipakai apa adanya saat Excel dibuat.
"""
import os

from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QTableWidget,
    QVBoxLayout,
    QWidget,
)

import data_fisik as df

from . import komponen as ui
from . import tema
from .editor_fisik import _PanelData, _sel, _tinggi_tabel
from .panel_fisik import angka, baca_angka, vol

BAGIAN = (("pekerjaan", "Pekerjaan yang dilaksanakan", (("Uraian pekerjaan", 260, "w"), ("Volume", 80, "e"),
                                                         ("Sat", 56, "center"))),
          ("tenaga", "Tenaga kerja", (("Jenis tenaga", 200, "w"), ("Jumlah (orang)", 100, "e"))),
          ("bahan", "Bahan didatangkan", (("Nama bahan", 220, "w"), ("Jumlah", 80, "e"), ("Sat", 56, "center"))),
          ("alat", "Peralatan", (("Nama alat", 220, "w"), ("Jumlah", 80, "e"), ("Sat", 56, "center"))))


class _TabelBagian(QWidget):
    """Satu tabel bagian harian (editable) + tombol + Baris / Hapus Baris."""
    berubah = Signal(str, object)

    def __init__(self, kunci, judul, kolom, parent=None):
        super().__init__(parent)
        self.setObjectName("transparan")
        self.kunci, self._mengisi = kunci, False
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(6)
        atas = QHBoxLayout()
        lb = QLabel(judul.upper())
        lb.setObjectName("seksi")
        atas.addWidget(lb)
        atas.addStretch(1)
        self.b_tambah = ui.buat_tombol("+ Baris", self._tambah)
        self.b_hapus = ui.buat_tombol("Hapus Baris", self._hapus)
        for b in (self.b_tambah, self.b_hapus):
            b.setStyleSheet("padding: 3px 10px; font-size: 11px;")
            atas.addWidget(b)
        lay.addLayout(atas)
        self.tv = QTableWidget()
        ui.atur_tabel(self.tv, [(f"k{i}", lbk, w, a) for i, (lbk, w, a) in enumerate(kolom)],
                      stretch_kol=("k0",), baris_tinggi=28)
        self.tv.setEditTriggers(QAbstractItemView.EditTrigger.DoubleClicked |
                                QAbstractItemView.EditTrigger.EditKeyPressed |
                                QAbstractItemView.EditTrigger.AnyKeyPressed)
        self.tv.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectItems)
        self.tv.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.tv.itemChanged.connect(self._ubah)
        self.kolom = kolom
        lay.addWidget(self.tv)

    def isi(self, baris, edit=True):
        self._mengisi = True
        self.tv.setRowCount(0)
        c_edit = tema.warna("AKSEN_LEMBUT") if edit else None
        for b in baris:
            r = self.tv.rowCount()
            self.tv.insertRow(r)
            for c, v in enumerate(b):
                if c > 0 and isinstance(v, (int, float)):
                    teks = angka(v, 0) if self.kunci == "tenaga" else vol(v)
                else:
                    teks = "" if v is None else str(v)
                self.tv.setItem(r, c, _sel(teks, self.kolom[c][2], edit=edit, bg=c_edit if c > 0 else None))
        self._mengisi = False
        for b in (self.b_tambah, self.b_hapus):
            b.setEnabled(edit)
        _tinggi_tabel(self.tv, minimal=90)

    def nilai(self):
        hasil = []
        for r in range(self.tv.rowCount()):
            sel = [(self.tv.item(r, c).text().strip() if self.tv.item(r, c) else "") for c in range(len(self.kolom))]
            if not sel[0]:
                continue
            baris = [sel[0]]
            for c in range(1, len(sel)):
                if self.kolom[c][2] == "e":
                    try:
                        baris.append(baca_angka(sel[c]) or 0)
                    except ValueError:
                        raise ValueError(f"'{sel[c]}' bukan angka ({sel[0]}).")
                else:
                    baris.append(sel[c])
            hasil.append(baris)
        if self.kunci == "tenaga":
            return {b[0]: int(round(b[1])) if float(b[1]).is_integer() else b[1] for b in hasil if b[1]}
        return hasil

    def _ubah(self, _it):
        if self._mengisi:
            return
        try:
            v = self.nilai()
        except ValueError as e:
            ui.peringatan(self, "Laporan Harian", str(e))
            return
        self.berubah.emit(self.kunci, v)

    def _tambah(self):
        self._mengisi = True
        r = self.tv.currentRow() + 1 if self.tv.currentRow() >= 0 else self.tv.rowCount()
        self.tv.insertRow(r)
        c_edit = tema.warna("AKSEN_LEMBUT")
        for c in range(len(self.kolom)):
            self.tv.setItem(r, c, _sel("", self.kolom[c][2], edit=True, bg=c_edit if c > 0 else None))
        self._mengisi = False
        _tinggi_tabel(self.tv, minimal=90)
        self.tv.setCurrentCell(r, 0)
        self.tv.editItem(self.tv.item(r, 0))

    def _hapus(self):
        r = self.tv.currentRow()
        if r < 0:
            return
        self.tv.removeRow(r)
        _tinggi_tabel(self.tv, minimal=90)
        self._ubah(None)


class PanelHarian(_PanelData):
    def __init__(self, app, konteks, parent=None):
        super().__init__(konteks, parent)
        self.app = app
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(12)

        atas = ui.baris_polos()
        al = QHBoxLayout(atas)
        al.setContentsMargins(4, 0, 4, 0)
        al.setSpacing(8)
        self.cb_mg = QComboBox()
        self.cb_mg.setMinimumWidth(130)
        self.cb_mg.currentIndexChanged.connect(lambda _i: self._isi_hari())
        self.b_kiri = ui.buat_tombol("‹", lambda: self._geser(-1))
        self.b_kanan = ui.buat_tombol("›", lambda: self._geser(1))
        self.cb_hari = QComboBox()
        self.cb_hari.setMinimumWidth(260)
        self.cb_hari.currentIndexChanged.connect(lambda _i: self.isi())
        al.addWidget(self.cb_mg)
        al.addWidget(self.b_kiri)
        al.addWidget(self.cb_hari)
        al.addWidget(self.b_kanan)
        self.p_status = ui.Pil("—")
        al.addWidget(self.p_status)
        al.addStretch(1)
        al.addWidget(QLabel("Cuaca"))
        self.cb_cuaca = QComboBox()
        self.cb_cuaca.setEditable(True)
        self.cb_cuaca.addItems(df.CUACA)
        self.cb_cuaca.setMinimumWidth(180)
        self.cb_cuaca.activated.connect(lambda _i: self._ubah_cuaca())
        self.cb_cuaca.lineEdit().editingFinished.connect(self._ubah_cuaca)
        al.addWidget(self.cb_cuaca)
        lay.addWidget(atas)

        aksi = ui.baris_polos()
        ak = QHBoxLayout(aksi)
        ak.setContentsMargins(4, 0, 4, 0)
        self.lbl = QLabel("")
        self.lbl.setObjectName("sub")
        self.lbl.setWordWrap(True)
        ak.addWidget(self.lbl, 1)
        self.b_kembali = ui.buat_tombol("Kembalikan Hari Ini ke Hasil Hitung", self._kembalikan)
        self.b_susun = ui.buat_tombol("Susun Harian dari Mingguan", self._susun, gaya="lembut")
        ak.addWidget(self.b_kembali)
        ak.addWidget(self.b_susun)
        app.tombol_fisik.append(self.b_susun)
        lay.addWidget(aksi)

        k = ui.Kartu()
        grid = QGridLayout(k)
        grid.setContentsMargins(14, 14, 14, 14)
        grid.setHorizontalSpacing(18)
        grid.setVerticalSpacing(14)
        self.tabel = {}
        for i, (kunci, judul, kolom) in enumerate(BAGIAN):
            t = _TabelBagian(kunci, judul, kolom)
            t.berubah.connect(self._ubah)
            self.tabel[kunci] = t
            grid.addWidget(t, i // 2, i % 2, Qt.AlignmentFlag.AlignTop)
        grid.setColumnStretch(0, 1)
        grid.setColumnStretch(1, 1)
        lay.addWidget(k)
        cat = QLabel("Semua sel bisa diedit (klik 2× / ketik); hari yang diedit ditandai 'Diubah' dan dipakai apa adanya "
                     "saat Simpan ke Excel / Bangun Ulang. 'Susun Harian' menghitung ulang dari volume Mingguan (hari "
                     "yang diubah tidak ditimpa).")
        cat.setObjectName("kecil")
        cat.setWordWrap(True)
        lay.addWidget(cat)
        lay.addStretch(1)

    # -- isi pilihan minggu/hari
    def muat(self):
        d = self.kt.data
        lama_mg, lama_hari = self.cb_mg.currentData(), self.cb_hari.currentData()
        self.cb_mg.blockSignals(True)
        self.cb_mg.clear()
        mg = df.harian_minggu(d) if d else {}
        for w in sorted(mg):
            self.cb_mg.addItem(f"Minggu {df.romawi(w)}", w)
        if mg:
            pilih = lama_mg if lama_mg in mg else max(mg)
            self.cb_mg.setCurrentIndex(sorted(mg).index(pilih))
        self.cb_mg.blockSignals(False)
        self._isi_hari(lama_hari)

    def _isi_hari(self, pilih=None):
        d = self.kt.data
        w = self.cb_mg.currentData()
        self.cb_hari.blockSignals(True)
        self.cb_hari.clear()
        tgl = (df.harian_minggu(d).get(w) or []) if d and w is not None else []
        hh = df.harian_hari(d) if d else {}
        for t in tgl:
            x = hh[t]
            tag = "  · libur" if x.get("libur") else ("  · diubah" if x.get("diubah") else "")
            self.cb_hari.addItem(f"{x.get('hari', '')}, {df.teks_kontrak('tglspk', t)}{tag}", t)
        if tgl:
            self.cb_hari.setCurrentIndex(tgl.index(pilih) if pilih in tgl else 0)
        self.cb_hari.blockSignals(False)
        self.isi()

    def _geser(self, arah):
        i = self.cb_hari.currentIndex() + arah
        if 0 <= i < self.cb_hari.count():
            self.cb_hari.setCurrentIndex(i)
        elif self.cb_mg.count():  # pindah minggu
            j = self.cb_mg.currentIndex() + arah
            if 0 <= j < self.cb_mg.count():
                self.cb_mg.setCurrentIndex(j)
                self.cb_hari.setCurrentIndex(0 if arah > 0 else self.cb_hari.count() - 1)

    def isi(self):
        d = self.kt.data
        t = self.cb_hari.currentData()
        x = df.harian_hari(d).get(t) if d and t else None
        ada = x is not None
        for w in (self.cb_mg, self.cb_hari, self.b_kiri, self.b_kanan, self.cb_cuaca, self.b_kembali):
            w.setEnabled(ada)
        self.b_susun.setEnabled(bool(d))
        if not ada:
            for tb in self.tabel.values():
                tb.isi([], edit=False)
            self.p_status.atur("Belum disusun", "KARTU_2", "REDUP")
            out = (d or {}).get("output") or ""
            self.lbl.setText("Laporan Harian belum disusun. Klik 'Susun Harian dari Mingguan' (perlu file Excel proyek; "
                             "volume Mingguan disimpan ke Excel dulu bila perlu)." if d and out else
                             "Buat file Excel proyek dulu (tab Output Excel), lalu susun Laporan Harian.")
            return
        libur = x.get("libur")
        self.tabel["pekerjaan"].isi(x.get("pekerjaan") or [])
        self.tabel["tenaga"].isi([[k, v] for k, v in (x.get("tenaga") or {}).items()])
        self.tabel["bahan"].isi(x.get("bahan") or [])
        self.tabel["alat"].isi(x.get("alat") or [])
        self.cb_cuaca.blockSignals(True)
        self.cb_cuaca.setCurrentText(x.get("cuaca") or "Cerah")
        self.cb_cuaca.blockSignals(False)
        if libur:
            self.p_status.atur(f"Libur: {libur}", "PERINGATAN_LEMBUT", "PERINGATAN")
        elif x.get("diubah"):
            self.p_status.atur("Diubah di aplikasi", "AKSEN_LEMBUT", "AKSEN")
        else:
            self.p_status.atur("Hasil hitung", "SUKSES_LEMBUT", "SUKSES")
        self.b_kembali.setEnabled(bool(x.get("diubah")))
        usang = df.harian_usang(d)
        self.lbl.setText(("⚠ Volume Mingguan berubah sesudah Laporan Harian disusun — klik 'Susun Harian dari Mingguan'. "
                          if usang else "") +
                         f"{len(x.get('pekerjaan') or [])} pekerjaan · "
                         f"{sum(float(v or 0) for v in (x.get('tenaga') or {}).values()):g} orang · "
                         f"{len(x.get('bahan') or [])} bahan · {len(x.get('alat') or [])} alat")

    # -- edit
    def _ubah(self, bagian, nilai):
        t = self.cb_hari.currentData()
        if not t:
            return
        df.harian_set(self.kt.data, t, bagian, nilai)
        self._simpan()
        self._segarkan_label()

    def _ubah_cuaca(self):
        t = self.cb_hari.currentData()
        x = df.harian_hari(self.kt.data).get(t) if t and self.kt.data else None
        if x is None or (x.get("cuaca") or "Cerah") == self.cb_cuaca.currentText().strip():
            return
        df.harian_set(self.kt.data, t, "cuaca", self.cb_cuaca.currentText().strip() or "Cerah")
        self._simpan()
        self._segarkan_label()

    def _segarkan_label(self):
        i = self.cb_hari.currentIndex()
        t = self.cb_hari.currentData()
        x = df.harian_hari(self.kt.data).get(t) or {}
        teks = self.cb_hari.itemText(i).split("  · ")[0]
        self.cb_hari.setItemText(i, teks + ("  · libur" if x.get("libur") else "  · diubah" if x.get("diubah") else ""))
        if not x.get("libur"):
            self.p_status.atur("Diubah di aplikasi", "AKSEN_LEMBUT", "AKSEN")
        self.b_kembali.setEnabled(True)

    def _kembalikan(self):
        t = self.cb_hari.currentData()
        if not t or not ui.tanya_ya_tidak(self, "Laporan Harian", "Hari ini dikembalikan ke hasil hitung pada 'Susun "
                                                                  "Harian' berikutnya. Lanjutkan?"):
            return
        df.harian_kembalikan(self.kt.data, t)
        self._simpan()
        self._isi_hari(t)

    def _susun(self):
        d = self.kt.data
        if not d:
            return
        out = d.get("output") or ""
        if not os.path.exists(out):
            ui.peringatan(self, "Laporan Harian", "File Excel proyek belum ada: buat dulu lewat tab Output Excel "
                                                  "(Bangun Ulang Excel).")
            return
        if df.perlu_bangun(d):
            ui.peringatan(self, "Laporan Harian", "RAB / jadwal / kontrak diubah sesudah Excel dibuat: Bangun Ulang "
                                                  "Excel dulu (tab Output Excel).")
            return
        self.app.pn_mingguan.simpan_sekarang()
        self.kt.simpan()
        self.app._job_data_fisik = True
        self.app.jalankan([os.path.join(self.app.here, "data_fisik.py"), "harian", "--proyek", self.kt.folder],
                          "Susun Laporan Harian", hasil=None)
