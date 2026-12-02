#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Komponen UI Qt (PySide6) bergaya iOS untuk Civil AI Workspace:
Kartu, KartuKlik, Grup, GrupLipat, SegmenPilihan, NotebookSegmen,
LencanaIkon, Pil, Tombol, ScrollHalaman, KurvaWidget (QPainter antialiased),
dan helper dialog / tabel yang adaptif pada mode Terang & Gelap.
"""
import os
import weakref

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QColor, QIcon, QPainter, QPainterPath, QPen, QPixmap
from PySide6.QtWidgets import (
    QAbstractItemView,
    QButtonGroup,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMenu,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QStackedWidget,
    QStyledItemDelegate,
    QTableWidget,
    QTableWidgetItem,
    QTreeWidget,
    QVBoxLayout,
    QWidget,
)

from . import tema

IKON = {"ico": None, "png": None}
_PENYEGAR = weakref.WeakSet()


def daftar_penyegar(w):
    _PENYEGAR.add(w)


def segarkan_semua():
    for w in list(_PENYEGAR):
        try:
            w.segarkan_tema()
        except RuntimeError:
            pass


def pasang_ikon(jendela):
    """Pasang ikon aplikasi di jendela Qt."""
    for p in (IKON.get("ico"), IKON.get("png")):
        if p and os.path.exists(p):
            jendela.setWindowIcon(QIcon(p))
            return


def _polesan(w):
    st = w.style()
    if st is not None:
        st.unpolish(w)
        st.polish(w)


def buat_tombol(teks="", klik=None, gaya="biasa", lebar=None):
    b = QPushButton(str(teks).replace("&", "&&"))
    if gaya and gaya != "biasa":
        b.setProperty("gaya", gaya)
        _polesan(b)
    b.setCursor(Qt.CursorShape.PointingHandCursor)
    if lebar:
        b.setMinimumWidth(int(lebar))
    if klik is not None:
        b.clicked.connect(klik)
    return b


def garis(orient="h"):
    g = QFrame()
    g.setObjectName("garis_h" if orient == "h" else "garis_v")
    return g


class Kartu(QFrame):
    """Kartu membulat bergaya iOS."""

    def __init__(self, parent=None, lembut=False):
        super().__init__(parent)
        self.setObjectName("kartu_lembut" if lembut else "kartu")


def baris_polos():
    """Wadah transparan tanpa kartu (baris ringkasan / tombol di atas tabel)."""
    w = QWidget()
    w.setObjectName("transparan")
    return w


class KartuKlik(QFrame):
    """Kartu interaktif yang dapat diklik untuk membuka halaman/aksi."""

    diklik = Signal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("kartu_klik")
        self.setCursor(Qt.CursorShape.PointingHandCursor)

    def mousePressEvent(self, ev):
        if ev.button() == Qt.MouseButton.LeftButton:
            self.diklik.emit()
        super().mousePressEvent(ev)


class LencanaIkon(QLabel):
    """Kotak ikon membulat ala ikon app iOS."""

    def __init__(self, ikon="◆", warna_bg="AKSEN_LEMBUT", warna_fg="AKSEN", ukuran=38, parent=None):
        super().__init__(ikon, parent)
        self._bg = warna_bg
        self._fg = warna_fg
        self._ukuran = ukuran
        self.setFixedSize(ukuran, ukuran)
        self.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.segarkan_tema()
        daftar_penyegar(self)

    def segarkan_tema(self):
        bg = tema.warna(self._bg)
        fg = tema.warna(self._fg)
        radius = max(8, round(self._ukuran * 0.28))
        pt = max(13, round(self._ukuran * 0.45))
        self.setStyleSheet(
            f"background-color: {bg}; color: {fg}; border-radius: {radius}px; "
            f"font-size: {pt}px; font-weight: 700;"
        )


class Pil(QLabel):
    """Kapsul status bergaya iOS."""

    def __init__(self, teks="", warna_bg="KARTU_2", warna_fg="REDUP", parent=None):
        super().__init__(teks, parent)
        self._bg = warna_bg
        self._fg = warna_fg
        self.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.setSizePolicy(QSizePolicy.Policy.Maximum, QSizePolicy.Policy.Fixed)
        self.segarkan_tema()
        daftar_penyegar(self)

    def atur(self, teks, warna_bg=None, warna_fg=None):
        self.setText(teks)
        if warna_bg is not None:
            self._bg = warna_bg
        if warna_fg is not None:
            self._fg = warna_fg
        self.segarkan_tema()

    def segarkan_tema(self):
        bg = tema.warna(self._bg)
        fg = tema.warna(self._fg)
        self.setStyleSheet(
            f"background-color: {bg}; color: {fg}; border-radius: 11px; "
            f"padding: 3px 10px; font-size: 11px; font-weight: 600;"
        )


class Grup(QWidget):
    """Wadah iOS Inset Grouped: tajuk huruf kapital + kartu isi + catatan kaki."""

    def __init__(self, judul="", catatan="", widget_kanan=None, parent=None):
        super().__init__(parent)
        self.setObjectName("transparan")
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(6)
        if judul or widget_kanan is not None:
            kepala = QHBoxLayout()
            kepala.setContentsMargins(6, 0, 6, 0)
            if judul:
                self.lbl_judul = QLabel(judul.upper())
                self.lbl_judul.setObjectName("seksi")
                kepala.addWidget(self.lbl_judul)
            kepala.addStretch(1)
            if widget_kanan is not None:
                kepala.addWidget(widget_kanan)
            lay.addLayout(kepala)
        self.isi = Kartu()
        self.lay_isi = QVBoxLayout(self.isi)
        self.lay_isi.setContentsMargins(18, 16, 18, 16)
        self.lay_isi.setSpacing(10)
        lay.addWidget(self.isi)
        if catatan:
            self.lbl_catatan = QLabel(catatan)
            self.lbl_catatan.setObjectName("kecil")
            self.lbl_catatan.setWordWrap(True)
            self.lbl_catatan.setContentsMargins(6, 0, 6, 0)
            lay.addWidget(self.lbl_catatan)


class GrupLipat(Kartu):
    """Kartu lipat (iOS Disclosure Group): ringkas saat tertutup, dijabarkan saat diklik."""

    def __init__(self, judul="", ringkas="", terbuka=False, parent=None):
        super().__init__(parent)
        self._judul_teks = judul
        self._terbuka = terbuka
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)

        kepala = QWidget()
        kepala.setCursor(Qt.CursorShape.PointingHandCursor)
        hk = QHBoxLayout(kepala)
        hk.setContentsMargins(16, 11, 16, 11)
        hk.setSpacing(8)
        self._panah = QLabel("▾" if terbuka else "▸")
        self._panah.setFixedWidth(14)
        self._panah.setStyleSheet(f"color: {tema.warna('AKSEN')}; font-weight: 700; font-size: 13px;")
        self._lbl_judul = QLabel(judul)
        self._lbl_judul.setStyleSheet("font-size: 13px; font-weight: 600;")
        self._lbl_ringkas = QLabel(ringkas)
        self._lbl_ringkas.setObjectName("sub")
        self._lbl_ringkas.setAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        hk.addWidget(self._panah)
        hk.addWidget(self._lbl_judul)
        hk.addStretch(1)
        hk.addWidget(self._lbl_ringkas)
        kepala.mousePressEvent = lambda ev: self.toggle() if ev.button() == Qt.MouseButton.LeftButton else None
        lay.addWidget(kepala)

        self._garis = garis("h")
        lay.addWidget(self._garis)
        self.isi = QWidget()
        self.isi.setObjectName("transparan")
        self.lay_isi = QVBoxLayout(self.isi)
        self.lay_isi.setContentsMargins(16, 12, 16, 14)
        self.lay_isi.setSpacing(8)
        lay.addWidget(self.isi)

        self._garis.setVisible(terbuka)
        self.isi.setVisible(terbuka)
        daftar_penyegar(self)

    def segarkan_tema(self):
        self._panah.setStyleSheet(f"color: {tema.warna('AKSEN')}; font-weight: 700; font-size: 13px;")

    def set_ringkas(self, teks):
        self._lbl_ringkas.setText(teks)

    def toggle(self, paksa=None):
        self._terbuka = (not self._terbuka) if paksa is None else bool(paksa)
        self._panah.setText("▾" if self._terbuka else "▸")
        self._garis.setVisible(self._terbuka)
        self.isi.setVisible(self._terbuka)


class SegmenPilihan(QFrame):
    """Kontrol segmen bergaya UISegmentedControl iOS."""

    berubah = Signal(int, str)

    def __init__(self, pilihan=(), aktif=0, padat=False, parent=None):
        super().__init__(parent)
        self.setObjectName("segmen_track")
        self.setSizePolicy(QSizePolicy.Policy.Maximum, QSizePolicy.Policy.Fixed)
        self._lay = QHBoxLayout(self)
        self._lay.setContentsMargins(3, 3, 3, 3)
        self._lay.setSpacing(2)
        self._grup = QButtonGroup(self)
        self._grup.setExclusive(True)
        self._tombol = []
        self._label = []
        self._padat = padat
        for t in pilihan:
            self.tambah(t)
        if self._tombol:
            self.set_index(min(aktif, len(self._tombol) - 1), sinyal=False)
        self._grup.idClicked.connect(self._saat_klik)

    def tambah(self, teks):
        idx = len(self._tombol)
        t_asli = str(teks)
        b = QPushButton(t_asli.replace("&", "&&"))
        b.setCheckable(True)
        b.setProperty("gaya", "segmen")
        if self._padat:
            b.setStyleSheet("padding: 5px 9px; font-size: 12px;")
        b.setCursor(Qt.CursorShape.PointingHandCursor)
        _polesan(b)
        self._grup.addButton(b, idx)
        self._lay.addWidget(b)
        self._tombol.append(b)
        self._label.append(t_asli)
        if len(self._tombol) == 1:
            b.setChecked(True)
        return idx

    def _saat_klik(self, idx):
        self.berubah.emit(idx, self._label[idx])

    def index(self):
        i = self._grup.checkedId()
        return i if i >= 0 else 0

    def teks_aktif(self):
        i = self.index()
        return self._label[i] if i < len(self._label) else ""

    def set_index(self, idx, sinyal=False):
        if 0 <= idx < len(self._tombol):
            self._tombol[idx].setChecked(True)
            if sinyal:
                self.berubah.emit(idx, self._label[idx])

    def set_teks(self, teks, sinyal=False):
        for i, lbl in enumerate(self._label):
            if lbl == teks:
                self.set_index(i, sinyal=sinyal)
                return


class _StackAktif(QWidget):
    """Pengganti QStackedWidget untuk NotebookSegmen: semua halaman di satu layout, hanya halaman aktif yang tampil,
    sehingga tinggi mengikuti halaman aktif (QStackedWidget selalu setinggi halaman terbesar -> blok kosong
    panjang di bawah tab yang pendek)."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("transparan")
        self._lay = QVBoxLayout(self)
        self._lay.setContentsMargins(0, 0, 0, 0)
        self._lay.setSpacing(0)
        self._hal = []
        self._aktif = -1

    def addWidget(self, w):
        self._hal.append(w)
        self._lay.addWidget(w)
        if self._aktif < 0:
            self._aktif = 0
        w.setVisible(len(self._hal) - 1 == self._aktif)
        return len(self._hal) - 1

    def setCurrentIndex(self, idx):
        if not 0 <= idx < len(self._hal):
            return
        self._aktif = idx
        for i, w in enumerate(self._hal):
            if i != idx:
                w.setVisible(False)
        self._hal[idx].setVisible(True)

    def currentIndex(self):
        return self._aktif

    def currentWidget(self):
        return self._hal[self._aktif] if 0 <= self._aktif < len(self._hal) else None

    def widget(self, i):
        return self._hal[i] if 0 <= i < len(self._hal) else None

    def count(self):
        return len(self._hal)


class NotebookSegmen(QWidget):
    """Gabungan SegmenPilihan iOS + QStackedWidget."""

    berubah = Signal(int)

    def __init__(self, padat=False, parent=None):
        super().__init__(parent)
        self.setObjectName("transparan")
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(12)
        self.segmen = SegmenPilihan((), padat=padat)
        self.stack = _StackAktif()
        lay.addWidget(self.segmen, 0, Qt.AlignmentFlag.AlignLeft)
        lay.addWidget(self.stack, 1)
        self.segmen.berubah.connect(self._pindah)

    def add(self, widget, teks):
        self.stack.addWidget(widget)
        self.segmen.tambah(teks.strip())
        self._sesuaikan_tinggi()

    def _sesuaikan_tinggi(self):
        self.updateGeometry()

    def _pindah(self, idx, _teks):
        self.stack.setCurrentIndex(idx)
        self._sesuaikan_tinggi()
        self.berubah.emit(idx)

    def select(self, idx):
        self.stack.setCurrentIndex(idx)
        self.segmen.set_index(idx, sinyal=False)
        self._sesuaikan_tinggi()

    def index(self):
        return self.stack.currentIndex()


class ScrollHalaman(QScrollArea):
    """Area gulir halus transparan untuk isi halaman."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWidgetResizable(True)
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.viewport().setObjectName("transparan")
        wadah = QWidget()
        wadah.setObjectName("transparan")
        self.lay = QVBoxLayout(wadah)
        self.lay.setContentsMargins(28, 6, 28, 20)
        self.lay.setSpacing(14)
        self.setWidget(wadah)


class DelegasiLatar(QStyledItemDelegate):
    """QSS 'QTableWidget::item' membuat Qt mengabaikan warna latar per sel (BackgroundRole): latar dilukis dulu
    di sini (penanda kuning RAB, kolom yang bisa diedit, dll.), lalu isi sel digambar seperti biasa."""

    def paint(self, painter, option, index):
        bg = index.data(Qt.ItemDataRole.BackgroundRole)
        if bg is not None:
            painter.fillRect(option.rect, bg)
        super().paint(painter, option, index)


def atur_tabel(tv, kolom, stretch_kol=(), pilih="single", header_tinggi=32, baris_tinggi=32):
    """Konfigurasi QTableWidget dengan gaya tabel iOS yang bersih."""
    if not isinstance(tv.itemDelegate(), DelegasiLatar):
        tv.setItemDelegate(DelegasiLatar(tv))
    tv.setColumnCount(len(kolom))
    tv.setHorizontalHeaderLabels([k[1] for k in kolom])
    tv.verticalHeader().setVisible(False)
    tv.verticalHeader().setDefaultSectionSize(baris_tinggi)
    tv.setAlternatingRowColors(False)
    tv.setShowGrid(False)
    tv.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
    tv.setSelectionMode(
        QAbstractItemView.SelectionMode.ExtendedSelection if pilih == "extended"
        else QAbstractItemView.SelectionMode.NoSelection if pilih == "none"
        else QAbstractItemView.SelectionMode.SingleSelection
    )
    tv.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
    hdr = tv.horizontalHeader()
    hdr.setFixedHeight(header_tinggi)
    hdr.setHighlightSections(False)
    for idx, (cid, _judul, w, anc) in enumerate(kolom):
        mode = QHeaderView.ResizeMode.Stretch if cid in stretch_kol else QHeaderView.ResizeMode.Interactive
        hdr.setSectionResizeMode(idx, mode)
        if cid not in stretch_kol:
            tv.setColumnWidth(idx, w)
        _ = anc
    return tv


def item_tabel(teks="", anchor="w", warna_fg=None, warna_bg=None, tebal=False):
    it = QTableWidgetItem(str(teks))
    al = Qt.AlignmentFlag.AlignVCenter | (
        Qt.AlignmentFlag.AlignRight if anchor == "e"
        else Qt.AlignmentFlag.AlignHCenter if anchor == "center"
        else Qt.AlignmentFlag.AlignLeft
    )
    it.setTextAlignment(al)
    if warna_fg:
        it.setForeground(QColor(warna_fg))
    if warna_bg:
        it.setBackground(QColor(warna_bg))
    if tebal:
        f = it.font()
        f.setBold(True)
        it.setFont(f)
    return it


class KurvaWidget(QWidget):
    """Grafik Kurva-S & batang rencana mingguan menggunakan QPainter antialiased."""

    def __init__(self, tinggi=230, parent=None):
        super().__init__(parent)
        self.setMinimumHeight(tinggi)
        self._label = []
        self._seri = []
        self._batang = []
        self._judul = ""
        daftar_penyegar(self)

    def atur_data(self, label, seri, judul="", batang=None):
        self._label = list(label or [])
        self._seri = list(seri or [])
        self._batang = list(batang or [])
        self._judul = judul
        self.update()

    def segarkan_tema(self):
        self.update()

    def paintEvent(self, _ev):
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        w, h = self.width(), self.height()

        bg = QColor(tema.warna("KARTU"))
        garis = QColor(tema.warna("GARIS"))
        teks = QColor(tema.warna("TEKS"))
        redup = QColor(tema.warna("REDUP"))
        aksen_lembut = QColor(tema.warna("AKSEN_LEMBUT"))

        p.fillRect(0, 0, w, h, bg)

        ki, ka, at, ba = 48, 155 if self._seri else 24, 30 if self._judul else 16, 30
        lw = max(80, w - ki - ka)
        lh = max(60, h - at - ba)

        if self._judul:
            p.setPen(teks)
            p.setFont(tema.huruf(12, True))
            p.drawText(ki, 19, self._judul)

        p.setFont(tema.huruf(10))
        for pct_v in (0, 25, 50, 75, 100):
            y = at + lh - lh * pct_v / 100.0
            p.setPen(QPen(garis, 1))
            p.drawLine(int(ki), int(y), int(ki + lw), int(y))
            p.setPen(redup)
            p.drawText(4, int(y - 7), ki - 10, 14, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter,
                       f"{pct_v}%")

        n = max([len(s[1]) for s in self._seri] + [len(self._batang)], default=0)
        if n == 0:
            return

        if self._batang:
            bw = lw / n
            maks = max(self._batang) or 1
            skala = max(maks, 25)
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(aksen_lembut)
            for i, v in enumerate(self._batang):
                bh = lh * v / skala
                p.drawRoundedRect(ki + i * bw + 2, at + lh - bh, max(2, bw - 4), bh, 3, 3)

        dx = lw / max(n - 1, 1)
        langkah = max(1, n // 12)
        p.setPen(redup)
        for i in range(0, n, langkah):
            lbl = self._label[i] if i < len(self._label) and self._label[i] else str(i + 1)
            x = ki + dx * i
            p.drawText(int(x - 18), int(at + lh + 6), 36, 18, Qt.AlignmentFlag.AlignCenter, str(lbl))

        for j, (nama, nilai, wr, putus) in enumerate(self._seri):
            titik = [(ki + dx * i, at + lh - lh * min(max(v, 0.0), 1.05))
                     for i, v in enumerate(nilai) if v is not None]
            pen = QPen(QColor(wr), 2.4)
            if putus:
                pen.setStyle(Qt.PenStyle.DashLine)
            p.setPen(pen)
            p.setBrush(Qt.BrushStyle.NoBrush)  # garis saja (kuas titik seri sebelumnya jangan mengisi path)
            if len(titik) >= 2:
                path = QPainterPath()
                path.moveTo(*titik[0])
                for x, y in titik[1:]:
                    path.lineTo(x, y)
                p.drawPath(path)
            p.setBrush(QColor(wr))
            for x, y in titik:
                p.drawEllipse(int(x - 3), int(y - 3), 6, 6)
            if ka > 40:
                ly = at + 12 + j * 20
                p.setPen(pen)
                p.drawLine(int(w - ka + 14), int(ly), int(w - ka + 36), int(ly))
                p.setPen(teks)
                p.drawText(int(w - ka + 42), int(ly - 8), ka - 46, 16, Qt.AlignmentFlag.AlignVCenter, nama)


def info(parent, judul, pesan):
    QMessageBox.information(parent, judul, pesan)


def peringatan(parent, judul, pesan):
    QMessageBox.warning(parent, judul, pesan)


def galat(parent, judul, pesan):
    QMessageBox.critical(parent, judul, pesan)


def tanya_ya_tidak(parent, judul, pesan, peringatan_ikon=False):
    ikon = QMessageBox.Icon.Warning if peringatan_ikon else QMessageBox.Icon.Question
    box = QMessageBox(ikon, judul, pesan, QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No, parent)
    box.button(QMessageBox.StandardButton.Yes).setText("Ya")
    box.button(QMessageBox.StandardButton.No).setText("Tidak")
    return box.exec() == QMessageBox.StandardButton.Yes


def tanya_ok_batal(parent, judul, pesan):
    box = QMessageBox(QMessageBox.Icon.Question, judul, pesan,
                      QMessageBox.StandardButton.Ok | QMessageBox.StandardButton.Cancel, parent)
    box.button(QMessageBox.StandardButton.Ok).setText("Lanjut")
    box.button(QMessageBox.StandardButton.Cancel).setText("Batal")
    return box.exec() == QMessageBox.StandardButton.Ok


class _KartuJenis(QFrame):
    """Kartu mini jenis laporan / komponen dengan aksen garis vertikal kiri sesuai tema."""

    diklik = Signal(str)

    def __init__(self, key, judul, sub, warna_aksen="AKSEN", parent=None):
        super().__init__(parent)
        self._key = key
        self._aksen = warna_aksen
        self.setObjectName("kartu_klik")
        self.setCursor(Qt.CursorShape.PointingHandCursor)

        lay = QHBoxLayout(self)
        lay.setContentsMargins(6, 8, 12, 8)
        lay.setSpacing(10)

        self._bar = QFrame()
        self._bar.setFixedWidth(3)
        lay.addWidget(self._bar)

        isi = QVBoxLayout()
        isi.setContentsMargins(0, 2, 0, 2)
        isi.setSpacing(2)
        self._lbl_j = QLabel(judul)
        self._lbl_j.setStyleSheet("font-size: 13px; font-weight: 700;")
        self._lbl_s = QLabel(sub)
        self._lbl_s.setObjectName("kecil")
        self._lbl_s.setWordWrap(True)
        isi.addWidget(self._lbl_j)
        isi.addWidget(self._lbl_s)
        isi.addStretch(1)
        lay.addLayout(isi, 1)

        self.segarkan_tema()
        daftar_penyegar(self)

    def segarkan_tema(self):
        wr = tema.warna(self._aksen)
        self._bar.setStyleSheet(f"background-color: {wr}; border-radius: 1px;")

    def mousePressEvent(self, ev):
        if ev.button() == Qt.MouseButton.LeftButton:
            self.diklik.emit(self._key)
        super().mousePressEvent(ev)


class _BarisProyek(QFrame):
    """Satu baris proyek di dalam kartu Daftar Proyek (judul, metadata, status, progres bar)."""

    dipilih = Signal(str)
    dibuka = Signal(str)

    def __init__(self, data, warna_aksen="AKSEN", pakai_progres=True,
                 on_menu=None, parent=None):
        super().__init__(parent)
        self._pid = data["id"]
        self._aksen = warna_aksen
        self._terpilih = False
        self._status = data.get("status") or ("Baru", "KARTU_2", "REDUP")
        self.setCursor(Qt.CursorShape.PointingHandCursor)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(18, 13, 18, 13)
        lay.setSpacing(6)

        atas = QHBoxLayout()
        atas.setSpacing(8)
        self._lbl_nama = QLabel(data["nama"])
        self._lbl_nama.setStyleSheet("font-size: 14px; font-weight: 700;")
        atas.addWidget(self._lbl_nama)
        self._pil_aktif = Pil("Aktif", "AKSEN_LEMBUT", "AKSEN")
        self._pil_aktif.setVisible(bool(data.get("aktif")))
        atas.addWidget(self._pil_aktif)
        atas.addStretch(1)

        st_teks, st_bg, st_fg = self._status
        atas.addWidget(Pil(st_teks, st_bg, st_fg))

        b_buka = buat_tombol("Buka  ›", lambda: self.dibuka.emit(self._pid))
        b_buka.setStyleSheet("padding: 3px 10px; font-size: 11px;")
        atas.addWidget(b_buka)

        if on_menu:
            b_menu = QPushButton("⋯")
            b_menu.setCursor(Qt.CursorShape.PointingHandCursor)
            b_menu.setFixedSize(28, 24)
            b_menu.setStyleSheet("padding: 0px; font-size: 14px; font-weight: 700;")
            b_menu.clicked.connect(lambda _=False, b=b_menu: on_menu(self._pid, b))
            atas.addWidget(b_menu)
        lay.addLayout(atas)

        self._lbl_ket = QLabel(data.get("ket") or "")
        self._lbl_ket.setObjectName("kecil")
        self._lbl_ket.setWordWrap(True)
        lay.addWidget(self._lbl_ket)

        self._pb = None
        if pakai_progres and data.get("progres") is not None:
            self._pb = QProgressBar()
            self._pb.setRange(0, 100)
            self._pb.setValue(max(0, min(100, int(data["progres"]))))
            self._pb.setTextVisible(False)
            self._pb_warna = data.get("warna_progres") or warna_aksen
            lay.addWidget(self._pb)

        self.segarkan_tema()
        daftar_penyegar(self)

    def atur_terpilih(self, ya):
        self._terpilih = bool(ya)
        self.setObjectName("baris_proyek")
        self.setProperty("pilih", "true" if ya else "false")
        self.segarkan_tema()

    def segarkan_tema(self):
        bg = tema.warna("KARTU_2") if self._terpilih else "transparent"
        self.setObjectName("baris_proyek")
        self.setStyleSheet(f"QFrame#baris_proyek {{ background-color: {bg}; border-radius: 8px; }}")
        if self._pb is not None:
            wr = tema.warna(self._pb_warna)
            trk = tema.warna("GARIS")
            self._pb.setStyleSheet(
                f"QProgressBar {{ background-color: {trk}; border: none; border-radius: 2px; "
                f"min-height: 4px; max-height: 4px; }}"
                f"QProgressBar::chunk {{ background-color: {wr}; border-radius: 2px; }}"
            )

    def mousePressEvent(self, ev):
        if ev.button() == Qt.MouseButton.LeftButton:
            self.dipilih.emit(self._pid)
        super().mousePressEvent(ev)

    def mouseDoubleClickEvent(self, ev):
        if ev.button() == Qt.MouseButton.LeftButton:
            self.dibuka.emit(self._pid)
        super().mouseDoubleClickEvent(ev)


class DashboardProyek(QWidget):
    """Dashboard Level 2 per modul bergaya kartu jenis + daftar proyek (adaptif tema Terang/Gelap iOS)."""

    def __init__(self, judul_modul, kartu_jenis=(), judul_jenis="Jenis laporan",
                 warna_aksen="AKSEN", teks_baru="Proyek baru", kolom_kartu=4,
                 pakai_progres=True, on_kembali=None, on_buka=None,
                 on_aksi_kartu=None, on_baru=None, on_rename=None,
                 on_hapus=None, on_duplikat=None, ekstra=None,
                 teks_kosong="Belum ada proyek.", parent=None):
        super().__init__(parent)
        self.setObjectName("transparan")
        self._warna_aksen = warna_aksen
        self._pakai_progres = pakai_progres
        self._on_kembali = on_kembali
        self._on_buka = on_buka
        self._on_aksi_kartu = on_aksi_kartu
        self._on_baru = on_baru
        self._on_rename = on_rename
        self._on_hapus = on_hapus
        self._on_duplikat = on_duplikat
        self._teks_kosong = teks_kosong
        self._rows = []
        self._baris_w = {}
        self._aktif_id = None
        self._pilih_id = None

        luar = QVBoxLayout(self)
        luar.setContentsMargins(0, 0, 0, 0)
        sc = QScrollArea()
        sc.setWidgetResizable(True)
        sc.setFrameShape(QFrame.Shape.NoFrame)
        sc.viewport().setObjectName("transparan")
        isi = QWidget()
        isi.setObjectName("transparan")
        sc.setWidget(isi)
        luar.addWidget(sc)

        lay = QVBoxLayout(isi)
        lay.setContentsMargins(28, 18, 28, 24)
        lay.setSpacing(14)

        # Bar atas: <- Kembali ke dashboard
        if on_kembali:
            b_back = QPushButton("←  Kembali ke dashboard")
            b_back.setCursor(Qt.CursorShape.PointingHandCursor)
            b_back.setStyleSheet("background: transparent; border: none; padding: 2px 0px; font-size: 13px; text-align: left;")
            b_back.clicked.connect(on_kembali)
            self._b_back = b_back
            lay.addWidget(b_back, 0, Qt.AlignmentFlag.AlignLeft)
        else:
            self._b_back = None

        # Header modul + jumlah proyek + tombol kanan
        hdr = QHBoxLayout()
        hdr.setSpacing(12)
        t_box = QVBoxLayout()
        t_box.setSpacing(2)
        jdl = QLabel(judul_modul)
        jdl.setObjectName("judul_besar")
        self.lbl_sub = QLabel("0 proyek terdaftar")
        self.lbl_sub.setObjectName("subjudul")
        t_box.addWidget(jdl)
        t_box.addWidget(self.lbl_sub)
        hdr.addLayout(t_box, 1)

        if ekstra:
            for txt, fn in ekstra:
                hdr.addWidget(buat_tombol(txt, fn))
        self.b_baru = buat_tombol(teks_baru, lambda: on_baru and on_baru(), gaya="aksi")
        hdr.addWidget(self.b_baru)
        lay.addLayout(hdr)

        # Seksi 1: Kartu Jenis laporan / Komponen
        if kartu_jenis:
            lbl_j = QLabel(judul_jenis)
            lbl_j.setStyleSheet("font-size: 14px; font-weight: 700; margin-top: 2px;")
            lay.addWidget(lbl_j)
            grid = QGridLayout()
            grid.setSpacing(10)
            cols = max(1, int(kolom_kartu))
            for idx, (k_, t_, s_) in enumerate(kartu_jenis):
                c_w = _KartuJenis(k_, t_, s_, warna_aksen=warna_aksen)
                c_w.diklik.connect(self._klik_kartu)
                grid.addWidget(c_w, idx // cols, idx % cols)
            for c in range(cols):
                grid.setColumnStretch(c, 1)
            lay.addLayout(grid)

        # Seksi 2: Daftar proyek
        d_hdr = QHBoxLayout()
        d_hdr.setSpacing(10)
        lbl_d = QLabel("Daftar proyek")
        lbl_d.setStyleSheet("font-size: 14px; font-weight: 700; margin-top: 4px;")
        d_hdr.addWidget(lbl_d)
        d_hdr.addStretch(1)
        self.e_cari = QLineEdit()
        self.e_cari.setPlaceholderText("Cari proyek…")
        self.e_cari.setFixedWidth(220)
        self.e_cari.textChanged.connect(self._isi_daftar)
        d_hdr.addWidget(self.e_cari)
        lay.addLayout(d_hdr)

        self._kartu_daftar = Kartu()
        self._lay_daftar = QVBoxLayout(self._kartu_daftar)
        self._lay_daftar.setContentsMargins(6, 6, 6, 6)
        self._lay_daftar.setSpacing(2)
        lay.addWidget(self._kartu_daftar)
        lay.addStretch(1)

        self.segarkan_tema()
        daftar_penyegar(self)

    def segarkan_tema(self):
        if self._b_back is not None:
            self._b_back.setStyleSheet(
                f"QPushButton {{ background: transparent; border: none; padding: 2px 0px; "
                f"font-size: 13px; color: {tema.warna('REDUP')}; font-weight: 600; }}"
                f"QPushButton:hover {{ color: {tema.warna('TEKS')}; }}"
            )

    def muat(self, rows, aktif_id=None):
        """rows: list[{'id', 'nama', 'ket', 'status': (teks, bg, fg), 'progres': int|None, 'warna_progres': str}]"""
        self._rows = list(rows or [])
        self._aktif_id = aktif_id
        if self._pilih_id not in {r["id"] for r in self._rows}:
            self._pilih_id = aktif_id if aktif_id in {r["id"] for r in self._rows} else (
                self._rows[0]["id"] if self._rows else None
            )
        self.lbl_sub.setText(f"{len(self._rows)} proyek terdaftar")
        self._isi_daftar()

    def _isi_daftar(self):
        while self._lay_daftar.count():
            it = self._lay_daftar.takeAt(0)
            w = it.widget()
            if w is not None:
                w.hide()
                w.setParent(None)
                w.deleteLater()
        self._baris_w.clear()

        kata = " ".join(self.e_cari.text().lower().split())
        tampil = [r for r in self._rows if not kata or kata in r["nama"].lower()
                  or kata in (r.get("ket") or "").lower()]

        if not tampil:
            kosong = QLabel(self._teks_kosong if not self._rows else "Tidak ada proyek yang cocok dengan pencarian.")
            kosong.setObjectName("sub")
            kosong.setAlignment(Qt.AlignmentFlag.AlignCenter)
            kosong.setContentsMargins(16, 28, 16, 28)
            self._lay_daftar.addWidget(kosong)
            return

        ada_menu = any((self._on_rename, self._on_duplikat, self._on_hapus))
        for i, r in enumerate(tampil):
            if i:
                self._lay_daftar.addWidget(garis("h"))
            item = dict(r, aktif=(r["id"] == self._aktif_id))
            row_w = _BarisProyek(
                item,
                warna_aksen=self._warna_aksen,
                pakai_progres=self._pakai_progres,
                on_menu=(self._buka_menu if ada_menu else None),
            )
            row_w.dipilih.connect(self._pilih_baris)
            row_w.dibuka.connect(self._buka_baris)
            row_w.atur_terpilih(r["id"] == self._pilih_id)
            self._baris_w[r["id"]] = row_w
            self._lay_daftar.addWidget(row_w)

    def _pilih_baris(self, pid):
        self._pilih_id = pid
        for k_, w in self._baris_w.items():
            w.atur_terpilih(k_ == pid)

    def _buka_baris(self, pid):
        self._pilih_id = pid
        if self._on_buka:
            self._on_buka(pid)

    def _klik_kartu(self, key):
        pid = self._pilih_id or self._aktif_id or (self._rows[0]["id"] if self._rows else None)
        if not pid:
            if self._on_baru:
                self._on_baru()
            return
        if self._on_aksi_kartu:
            self._on_aksi_kartu(key, pid)
        elif self._on_buka:
            self._on_buka(pid)

    def _buka_menu(self, pid, tombol):
        self._pilih_baris(pid)
        m = QMenu(self)
        m.addAction("Buka & Lanjutkan", lambda: self._buka_baris(pid))
        if self._on_rename:
            m.addAction("Ganti Nama…", lambda: self._on_rename(pid))
        if self._on_duplikat:
            m.addAction("Duplikat…", lambda: self._on_duplikat(pid))
        if self._on_hapus:
            m.addSeparator()
            m.addAction("Hapus…", lambda: self._on_hapus(pid))
        m.exec(tombol.mapToGlobal(tombol.rect().bottomLeft()))
