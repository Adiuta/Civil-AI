#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Panel data proyek Laporan Fisik (Qt): data proyek = sumber utama, Excel = output.
  - BarDataFisik   : status data & sinkron Excel + tombol Ambil dari Excel / Simpan ke Excel / Bangun Ulang Excel.
  - PanelMingguan  : pratinjau & editor Laporan Mingguan (volume 'dalam minggu ini' diketik di tabel; s/d lalu,
                     s/d ini, %, % thd bobot, rencana / realisasi / deviasi langsung dihitung). Simpan otomatis ke
                     data proyek (data_laporan.json).
  - PanelKurva     : kurva S rencana vs realisasi + tabel per minggu.
Semua hitungan di data_fisik.py (tanpa Qt).
"""
import os

from PySide6.QtCore import Qt, QTimer, Signal
from PySide6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QTableWidget,
    QVBoxLayout,
    QWidget,
)

import data_fisik as df

from . import komponen as ui
from . import tema


def angka(v, d=3, buang_nol=True):
    """Angka format Indonesia: 1.234,5 (buang_nol: nol desimal di belakang dibuang)."""
    if v in (None, ""):
        return ""
    try:
        v = float(v)
    except (TypeError, ValueError):
        return str(v)
    s = f"{v:,.{d}f}"
    if buang_nol and "." in s:
        s = s.rstrip("0").rstrip(".")
    return s.replace(",", "_").replace(".", ",").replace("_", ".")


def vol(v):
    """Volume: 2 desimal tetap (10,20)."""
    return angka(v, 2, False)


def rp(v):
    """Uang: pemisah ribuan titik, 2 desimal (250.813,42)."""
    return angka(v, 2, False)


def bobot(v):
    """Bobot / persen: 3 desimal tetap (0,654)."""
    return angka(v, 3, False)


def format_ketik_uang(teks):
    """Teks uang sedang diketik -> '1.250.000,5' (titik ribuan otomatis, koma desimal, maks 2 desimal)."""
    import re
    t = str(teks or "")
    neg = t.strip().startswith("-")
    t = re.sub(r"[^\d,]", "", t.replace(".", ""))
    if "," in t:
        a, b = t.split(",", 1)
        b = b.replace(",", "")[:2]
    else:
        a, b = t, None
    a = a.lstrip("0") or ("0" if (a or b is not None) else "")
    a_fmt = f"{int(a):,}".replace(",", ".") if a else ""
    return ("-" if neg and a_fmt else "") + a_fmt + ("," + b if b is not None else "")


def pasang_format_uang(le):
    """QLineEdit uang: titik ribuan & koma desimal otomatis saat mengetik (kursor tetap di posisi angkanya)."""
    def ubah(teks):
        pos = le.cursorPosition()
        n_sebelum = sum(1 for ch in teks[:pos] if ch.isdigit() or ch == ",")
        baru = format_ketik_uang(teks)
        if baru == teks:
            return
        le.blockSignals(True)
        le.setText(baru)
        le.blockSignals(False)
        i, n = 0, 0
        while i < len(baru) and n < n_sebelum:
            if baru[i].isdigit() or baru[i] == ",":
                n += 1
            i += 1
        le.setCursorPosition(i)
    le.textEdited.connect(ubah)
    le.setAlignment(Qt.AlignmentFlag.AlignRight)
    return le


class DelegasiUang(ui.DelegasiLatar):
    """Editor sel tabel uang dengan format ketik otomatis (titik ribuan, koma desimal)."""

    def createEditor(self, parent, option, index):
        ed = super().createEditor(parent, option, index)
        if hasattr(ed, "textEdited"):
            pasang_format_uang(ed)
        return ed

    def setEditorData(self, editor, index):
        super().setEditorData(editor, index)
        if hasattr(editor, "setText"):
            editor.setText(format_ketik_uang(editor.text()))


def baca_angka(teks):
    """'1,5' / '1.5' / '1.250,5' / '85.000' (ribuan) -> float; kosong -> None; salah -> ValueError."""
    import re
    s = str(teks or "").strip().replace(" ", "").replace("Rp", "").replace("rp", "")
    if not s or s == "-":
        return None
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"\d{1,3}(\.\d{3})+", s):  # titik pemisah ribuan (format Indonesia)
        s = s.replace(".", "")
    return float(s)


class KonteksFisik:
    """Data proyek aktif (folder + isi data_laporan.json) yang dibagi panel-panel."""

    def __init__(self):
        self.folder = ""
        self.data = None

    def muat(self, folder):
        self.folder = folder or ""
        self.data = df.muat(folder) if folder and df.ada(folder) else None
        return self.data

    def simpan(self, jeda_cadangan=10):
        if self.folder and self.data is not None:
            self.data = df.simpan(self.folder, self.data, jeda_cadangan=jeda_cadangan)


# ------------------------------------------------------------------ bar status & aksi Excel
class BarDataFisik(QWidget):
    """Status data proyek & tombol sinkron Excel. Aksi dijalankan lewat app.jalankan (log & antrean app)."""

    def __init__(self, app, konteks, parent=None):
        super().__init__(parent)
        self.setObjectName("transparan")  # baris di dalam kartu judul proyek (bukan kartu sendiri)
        self.app, self.kt = app, konteks
        lay = QHBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(10)
        kiri = QVBoxLayout()
        kiri.setSpacing(2)
        atas = QHBoxLayout()
        self.pil = ui.Pil("—")
        self.pil_ikut = []  # pil status lain (kartu kepala proyek) yang ikut diperbarui
        atas.addWidget(self.pil)
        atas.addStretch(1)
        kiri.addLayout(atas)
        self.lbl = QLabel("")
        self.lbl.setObjectName("sub")
        self.lbl.setWordWrap(True)
        kiri.addWidget(self.lbl)
        lay.addLayout(kiri, 1)
        self.b_ambil = ui.buat_tombol("Ambil dari Excel…", self.ambil)
        self.b_simpan = ui.buat_tombol("Simpan ke Excel", self.simpan_excel, gaya="aksi")
        self.b_bangun = ui.buat_tombol("Bangun Ulang Excel…", self.bangun, gaya="lembut")
        for b in (self.b_ambil, self.b_simpan, self.b_bangun):
            lay.addWidget(b)
            app.tombol_fisik.append(b)
        self.b_simpan.setToolTip("Tulis volume Mingguan yang diubah di aplikasi ke file Excel (hanya sel yang berubah), "
                                 "lalu perbarui Bulanan & MC-100.")
        self.b_bangun.setToolTip("Buat ulang file Excel utuh dari data proyek (file lama dicadangkan).")
        self.b_ambil.setToolTip("Baca file Excel laporan fisik menjadi data proyek (menimpa data di aplikasi).")

    def _status(self, teks, bg=None, fg=None):
        for p in [self.pil] + self.pil_ikut:
            p.atur(teks, bg, fg)

    def segarkan(self):
        d = self.kt.data
        if d is None:
            self._status("Belum ada", "KARTU_2", "REDUP")
            fk = (self.app.cfg_fisik() or {}).get("file_kerja") or ""
            self.lbl.setText("Data laporan belum ada di aplikasi. " + (
                f"Klik 'Ambil dari Excel…' untuk membaca {os.path.basename(fk)}." if fk and os.path.exists(fk)
                else "Buat laporan dari RAB (tab 'Buat dari RAB') atau ambil dari file Excel laporan fisik."))
            self.b_simpan.setEnabled(False)
            self.b_bangun.setEnabled(False)
            return
        self.b_bangun.setEnabled(True)
        out = d.get("output") or ""
        ada_x = bool(out) and os.path.exists(out)
        st = d.get("status") or {}
        if not ada_x:
            self._status("Excel belum ada", "PERINGATAN_LEMBUT", "PERINGATAN")
        elif df.perlu_bangun(d):
            self._status("Perlu bangun ulang Excel", "PERINGATAN_LEMBUT", "PERINGATAN")
        elif df.perlu_simpan_excel(d):
            self._status("Belum disimpan ke Excel", "PERINGATAN_LEMBUT", "PERINGATAN")
        else:
            self._status("Excel sesuai", "SUKSES_LEMBUT", "SUKSES")
        self.b_simpan.setEnabled(True)
        n_item = len(df.item_pekerjaan(d))
        n_mg = len(df.nomor_minggu(d))
        teks = (f"Excel: {os.path.basename(out) if out else '—'}{'' if ada_x or not out else ' (tidak ada)'}  ·  "
                f"{n_item} item, {n_mg} minggu")
        if st.get("edit"):
            teks += f"  ·  diubah {st['edit'][:16]}"
        if st.get("excel"):
            teks += f"  ·  Excel diperbarui {st['excel'][:16]}"
        self.lbl.setText(teks)

    # -- aksi
    def _skrip(self):
        return os.path.join(self.app.here, "data_fisik.py")

    def _jalankan(self, args, judul, hasil):
        self.kt.simpan()
        self.app._job_data_fisik = True
        self.app.jalankan([self._skrip()] + args + ["--proyek", self.kt.folder], judul, hasil=hasil)

    def ambil(self):
        if not self.kt.folder:
            return
        d = self.kt.data
        if d is not None and df.perlu_simpan_excel(d) and not ui.tanya_ya_tidak(
                self, "Ambil dari Excel",
                "Ada perubahan di aplikasi yang belum disimpan ke Excel.\n\n"
                "Ambil dari Excel akan MENIMPA data aplikasi dengan isi file Excel (data lama tetap dicadangkan "
                "di riwayat proyek). Lanjutkan?", peringatan_ikon=True):
            return
        awal = (d or {}).get("output") or (self.app.cfg_fisik() or {}).get("file_kerja") or ""
        p, _ = QFileDialog.getOpenFileName(self, "Ambil data dari file Excel laporan fisik", awal,
                                           "Excel (*.xlsx *.xlsm)")
        if not p:
            return
        self._jalankan(["impor", os.path.normpath(p)], "Ambil data dari Excel", None)

    def simpan_excel(self):
        d = self.kt.data
        if d is None:
            return
        out = d.get("output") or ""
        if not os.path.exists(out):
            if ui.tanya_ya_tidak(self, "Simpan ke Excel", f"File Excel belum ada:\n{out or '-'}\n\nBuat dari data "
                                                           "proyek sekarang?"):
                if out:
                    self._jalankan(["bangun", "--output", out], "Buat Excel laporan fisik", out)
                else:
                    self.bangun()
            return
        if df.perlu_bangun(d):
            if ui.tanya_ya_tidak(self, "Simpan ke Excel",
                                 "RAB, jadwal, data kontrak atau kop diubah di aplikasi: file Excel perlu DIBANGUN "
                                 f"ULANG dari data proyek.\n\n{out}\n\nFile lama dicadangkan dulu. Proses bisa "
                                 "beberapa menit. Lanjutkan?"):
                self._jalankan(["bangun", "--output", out], "Bangun ulang Excel", out)
            return
        self._jalankan(["excel"], "Simpan ke Excel", out)

    def bangun(self):
        d = self.kt.data
        if d is None:
            return
        nama = " ".join(str((self.app.cfg_fisik() or {}).get("nama") or "Proyek").split()).replace("/", "-")
        awal = d.get("output") or os.path.join(os.path.expanduser("~"), "Documents", f"Laporan Fisik {nama}.xlsx")
        p, _ = QFileDialog.getSaveFileName(self, "Simpan file Excel laporan fisik (dibuat dari data proyek)", awal,
                                           "Excel (*.xlsx)")
        if not p:
            return
        p = os.path.normpath(p if p.lower().endswith(".xlsx") else p + ".xlsx")
        if not ui.tanya_ya_tidak(
                self, "Bangun Ulang Excel",
                f"File Excel akan dibuat ulang dari data proyek:\n{p}\n\n"
                f"Tahap: {', '.join(x for x in d.get('langkah') or [] if x in df.BISA_BANGUN) or 'MC-0'}\n"
                "File lama (bila ada) dicadangkan dulu. Proses bisa beberapa menit. Lanjutkan?"):
            return
        self._jalankan(["bangun", "--output", p], "Bangun ulang Excel", p)


# ------------------------------------------------------------------ editor Laporan Mingguan
KOLOM_MG = (
    ("no", "No", 46, "center"), ("uraian", "Uraian Pekerjaan", 300, "w"), ("vol", "Volume", 78, "e"),
    ("sat", "Sat", 52, "center"), ("bobot", "Bobot %", 70, "e"), ("lalu", "s/d Mgg Lalu", 92, "e"),
    ("ini", "Dalam Mgg Ini ✎", 112, "e"), ("sd", "s/d Mgg Ini", 92, "e"), ("pct", "% Pek.", 72, "e"),
    ("thd", "% thd Bobot", 88, "e"),
)
K_INI = 6


class PanelMingguan(QWidget):
    berubah = Signal()

    def __init__(self, konteks, parent=None):
        super().__init__(parent)
        self.setObjectName("transparan")
        self.kt = konteks
        self._baris_data = []  # baris tabel -> indeks data['pekerjaan']
        self._mengisi = False
        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.setInterval(700)
        self._timer.timeout.connect(self._simpan_otomatis)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(12)

        k_atas = ui.baris_polos()
        ka = QHBoxLayout(k_atas)
        ka.setContentsMargins(4, 0, 4, 0)
        ka.setSpacing(8)
        self.b_kiri = ui.buat_tombol("‹", lambda: self._geser(-1))
        self.b_kanan = ui.buat_tombol("›", lambda: self._geser(1))
        self.cb = QComboBox()
        self.cb.setMinimumWidth(300)
        self.cb.currentIndexChanged.connect(lambda _i: self.isi_tabel())
        ka.addWidget(self.b_kiri)
        ka.addWidget(self.cb)
        ka.addWidget(self.b_kanan)
        ka.addStretch(1)
        self.p_ren = ui.Pil("Rencana —", "AKSEN_LEMBUT", "AKSEN")
        self.p_real = ui.Pil("Realisasi —", "SUKSES_LEMBUT", "SUKSES")
        self.p_dev = ui.Pil("Deviasi —")
        for p in (self.p_ren, self.p_real, self.p_dev):
            ka.addWidget(p)
        lay.addWidget(k_atas)

        k_tab = ui.Kartu()
        kt = QVBoxLayout(k_tab)
        kt.setContentsMargins(12, 12, 12, 12)
        kt.setSpacing(8)
        self.tv = QTableWidget()
        ui.atur_tabel(self.tv, KOLOM_MG, stretch_kol=("uraian",), baris_tinggi=30)
        self.tv.setEditTriggers(QAbstractItemView.EditTrigger.DoubleClicked |
                                QAbstractItemView.EditTrigger.EditKeyPressed |
                                QAbstractItemView.EditTrigger.AnyKeyPressed)
        self.tv.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectItems)
        self.tv.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.tv.itemChanged.connect(self._ubah_sel)
        kt.addWidget(self.tv)
        bawah = QHBoxLayout()
        self.lbl_info = QLabel("Ketik volume di kolom 'Dalam Mgg Ini' (Enter = turun ke item berikutnya). "
                               "Tersimpan otomatis ke data proyek; klik 'Simpan ke Excel' untuk menulis ke file.")
        self.lbl_info.setObjectName("kecil")
        self.lbl_info.setWordWrap(True)
        bawah.addWidget(self.lbl_info, 1)
        self.b_rencana = ui.buat_tombol("Isi Sesuai Rencana", self._isi_rencana, gaya="lembut")
        self.b_rencana.setToolTip("Isi item yang masih kosong di minggu ini dari rencana kurva S "
                                  "(volume × bobot rencana minggu ini / bobot item).")
        self.b_kosong = ui.buat_tombol("Kosongkan Minggu Ini", self._kosongkan)
        bawah.addWidget(self.b_rencana)
        bawah.addWidget(self.b_kosong)
        kt.addLayout(bawah)
        lay.addWidget(k_tab)
        lay.addStretch(1)

    # -- data
    def minggu_aktif(self):
        w = self.cb.currentData()
        return int(w) if w is not None else None

    def muat(self):
        d = self.kt.data
        lama = self.minggu_aktif()
        self.cb.blockSignals(True)
        self.cb.clear()
        if d:
            nomor = df.nomor_minggu(d)
            ada_isi = [int(k) for x in df.item_pekerjaan(d) for k, v in (x.get("dalam") or {}).items() if v]
            for w in nomor:
                self.cb.addItem(df.label_minggu(d, w), w)
            pilih = lama if lama in nomor else (max(ada_isi) if ada_isi else (nomor[0] if nomor else None))
            if pilih is not None:
                self.cb.setCurrentIndex(nomor.index(pilih))
        self.cb.blockSignals(False)
        self.isi_tabel()

    def _geser(self, arah):
        i = self.cb.currentIndex() + arah
        if 0 <= i < self.cb.count():
            self.cb.setCurrentIndex(i)

    def isi_tabel(self, fokus=None):
        d, w = self.kt.data, self.minggu_aktif()
        self._mengisi = True
        self.tv.setRowCount(0)
        self._baris_data = []
        aktif = bool(d) and w is not None
        for b in (self.b_rencana, self.b_kosong, self.b_kiri, self.b_kanan):
            b.setEnabled(aktif)
        if not aktif:
            self._mengisi = False
            self.p_ren.atur("Rencana —")
            self.p_real.atur("Realisasi —")
            self.p_dev.atur("Deviasi —", "KARTU_2", "REDUP")
            self._tinggi()
            return
        m = df.minggu(d, w)
        c_teks, c_redup = tema.warna("TEKS"), tema.warna("REDUP")
        c_edit, c_lebih = tema.warna("AKSEN_LEMBUT"), tema.warna("BAHAYA_LEMBUT")
        n_lebih = 0
        for i, b in enumerate(m["baris"]):
            r = self.tv.rowCount()
            self.tv.insertRow(r)
            self._baris_data.append(i)
            item = b["jenis"] in ("item", "subitem")
            judul = b["jenis"] in ("grup", "subgrup")
            ur = ("    – " if b["jenis"] == "subitem" else "") + (b.get("uraian") or "")
            nilai = [b.get("no") if b["jenis"] != "subitem" else "", ur]
            if item:
                nilai += [vol(b.get("vol")), b.get("sat") or "", angka(b.get("bobot"), 3, False),
                          vol(b["sd_lalu"] or None), vol(b["ini"]), vol(b["sd_ini"] or None),
                          angka(b["persen"], 2, False) if b["sd_ini"] else "",
                          angka(b["thd_bobot"], 3, False) if b["sd_ini"] else ""]
            else:
                nilai += [""] * 8
            for c, v in enumerate(nilai):
                it = ui.item_tabel(v, KOLOM_MG[c][3], tebal=judul,
                                   warna_fg=c_redup if (item and c in (5, 7, 8, 9) and not b.get("sd_ini")) else c_teks)
                fl = Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable
                if item and c == K_INI:
                    fl |= Qt.ItemFlag.ItemIsEditable
                    it.setBackground(tema_qcolor(c_lebih if b.get("lebih") else c_edit))
                    it.setToolTip("Volume dikerjakan dalam minggu ini (ketik angka, kosongkan untuk hapus)")
                elif item and b.get("lebih") and c == 7:
                    it.setBackground(tema_qcolor(c_lebih))
                    it.setToolTip("s/d minggu ini melebihi volume kontrak")
                it.setFlags(fl)
                self.tv.setItem(r, c, it)
            n_lebih += 1 if b.get("lebih") else 0
        self._mengisi = False
        self.p_ren.atur(f"Rencana {angka(m['rencana'], 3, False)} %")
        self.p_real.atur(f"Realisasi {angka(m['realisasi'], 3, False)} %")
        dev = m["deviasi"]
        self.p_dev.atur(f"Deviasi {'+' if dev > 0 else ''}{angka(dev, 3, False)} %",
                        "SUKSES_LEMBUT" if dev >= 0 else "BAHAYA_LEMBUT", "SUKSES" if dev >= 0 else "BAHAYA")
        w_add = df.minggu_addendum(d)
        self.lbl_info.setText(
            (f"⚠ {n_lebih} item s/d minggu ini melebihi volume kontrak (merah).  " if n_lebih else "") +
            (f"Addendum mulai minggu {df.romawi(w_add)}: di Excel minggu itu dst. memakai volume & bobot CCO "
             "(Mingguan Add); persen di tabel ini dari volume kontrak awal.  " if w_add and w >= w_add else "") +
            "Ketik volume di kolom 'Dalam Mgg Ini' (Enter = turun ke item berikutnya). Tersimpan otomatis ke data "
            "proyek; klik 'Simpan ke Excel' untuk menulis ke file.")
        self._tinggi()
        if fokus is not None and fokus < self.tv.rowCount():
            self.tv.setCurrentCell(fokus, K_INI)
            self.tv.scrollToItem(self.tv.item(fokus, K_INI))

    def _tinggi(self):
        h = self.tv.horizontalHeader().height() + sum(self.tv.rowHeight(r) for r in range(self.tv.rowCount())) + 6
        self.tv.setFixedHeight(max(160, h))

    def _baris_item_berikut(self, r):
        d = self.kt.data
        for rr in range(r + 1, len(self._baris_data)):
            if d["pekerjaan"][self._baris_data[rr]]["jenis"] in ("item", "subitem"):
                return rr
        return r

    def _ubah_sel(self, it):
        if self._mengisi or it.column() != K_INI:
            return
        r, w = it.row(), self.minggu_aktif()
        try:
            v = baca_angka(it.text())
            if v is not None and v < 0:
                raise ValueError
        except ValueError:
            ui.peringatan(self, "Laporan Mingguan", f"'{it.text()}' bukan angka volume yang benar.")
            self.isi_tabel(fokus=r)
            return
        df.set_volume(self.kt.data, self._baris_data[r], w, v)
        self.isi_tabel(fokus=self._baris_item_berikut(r))
        self._jadwalkan()

    def _isi_rencana(self):
        w = self.minggu_aktif()
        n = df.isi_rencana(self.kt.data, w)
        if not n:
            ui.info(self, "Isi Sesuai Rencana", "Tidak ada item kosong yang punya rencana di minggu ini.")
            return
        self.isi_tabel()
        self._jadwalkan()

    def _kosongkan(self):
        w = self.minggu_aktif()
        if not ui.tanya_ya_tidak(self, "Kosongkan Minggu Ini",
                                 f"Hapus semua isian volume {df.label_minggu(self.kt.data, w).split('  ')[0]}?"):
            return
        if df.kosongkan_minggu(self.kt.data, w):
            self.isi_tabel()
            self._jadwalkan()

    def _jadwalkan(self):
        self._timer.start()
        self.berubah.emit()

    def _simpan_otomatis(self):
        try:
            self.kt.simpan(jeda_cadangan=10)
        except OSError as e:
            ui.galat(self, "Simpan data proyek", f"Gagal menyimpan data proyek:\n{e}")
        self.berubah.emit()

    def simpan_sekarang(self):
        if self._timer.isActive():
            self._timer.stop()
            self._simpan_otomatis()


def tema_qcolor(hexa):
    from PySide6.QtGui import QColor
    return QColor(hexa)


# ------------------------------------------------------------------ kurva S rencana vs realisasi
KOLOM_KV = (("mg", "Minggu", 120, "w"), ("tgl", "Periode", 170, "w"), ("rp", "Rencana / Mgg", 110, "e"),
            ("rk", "Rencana Kum.", 110, "e"), ("lp", "Realisasi / Mgg", 116, "e"), ("lk", "Realisasi Kum.", 116, "e"),
            ("dv", "Deviasi", 96, "e"))


class PanelKurva(QWidget):
    def __init__(self, konteks, parent=None):
        super().__init__(parent)
        self.setObjectName("transparan")
        self.kt = konteks
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(12)
        k = ui.Kartu()
        kl = QVBoxLayout(k)
        kl.setContentsMargins(14, 14, 14, 14)
        from .grafik_fisik import GrafikJadwal
        self.kurva = GrafikJadwal()  # bentuk sama dengan Time Schedule (Real Pel di Excel)
        kl.addWidget(self.kurva)
        kl.addWidget(ui.garis("h"))
        self.tv = QTableWidget()
        ui.atur_tabel(self.tv, KOLOM_KV, stretch_kol=("tgl",), pilih="none", baris_tinggi=30)
        self.tv.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        kl.addWidget(self.tv)  # grafik & tabel dalam satu kartu
        lay.addWidget(k)
        lay.addStretch(1)  # halaman di QStackedWidget setinggi halaman Mingguan: isi tetap rapat di atas

    def muat(self):
        d = self.kt.data
        self.tv.setRowCount(0)
        if not d:
            self.kurva.atur_data([], [], [], [], [], [], judul="Realisasi Pelaksanaan — data proyek belum ada")
            return
        nomor = df.nomor_minggu(d)
        per, kum = df.rencana(d)
        real = df.realisasi_kumulatif(d)
        self.kurva.atur_data(d.get("pekerjaan") or [], nomor, [df.romawi(w) for w in nomor], per, kum, real,
                             judul="Realisasi Pelaksanaan — Kurva S Rencana vs Realisasi")
        sebelum = 0.0
        for i, w in enumerate(nomor):
            r = self.tv.rowCount()
            self.tv.insertRow(r)
            lb = df.label_minggu(d, w).split("  ·  ")
            rk = real[i] if i < len(real) else None
            lp = (rk - sebelum) if rk is not None else None
            if rk is not None:
                sebelum = rk
            dv = (rk - kum[i]) if rk is not None else None
            nilai = [lb[0], lb[1] if len(lb) > 1 else "", angka(per[i], 3, False), angka(kum[i], 3, False),
                     angka(lp, 3, False) if lp is not None else "", angka(rk, 3, False) if rk is not None else "",
                     (("+" if dv > 0 else "") + angka(dv, 3, False)) if dv is not None else ""]
            for c, v in enumerate(nilai):
                fg = None
                if c == 6 and dv is not None:
                    fg = tema.warna("SUKSES" if dv >= 0 else "BAHAYA")
                self.tv.setItem(r, c, ui.item_tabel(v, KOLOM_KV[c][3], warna_fg=fg))
        h = self.tv.horizontalHeader().height() + sum(self.tv.rowHeight(r) for r in range(self.tv.rowCount())) + 6
        self.tv.setFixedHeight(max(120, h))
