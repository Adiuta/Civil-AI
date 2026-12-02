#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Grafik time schedule seperti sheet TS / Real Pel di Excel (QPainter):
baris pekerjaan (kiri) x kolom minggu; batang bobot rencana tiap item di minggunya (angka bobot di dalam batang);
kurva S kumulatif (0-100 %, sumbu kanan) digambar di atas bidang jadwal: rencana (putus-putus) dan bila ada,
realisasi (garis penuh, berhenti di minggu terakhir yang terisi). Baris bawah: rencana per minggu & kumulatif,
realisasi kumulatif & deviasi.
"""
from PySide6.QtCore import QRectF, Qt
from PySide6.QtGui import QColor, QFontMetrics, QPainter, QPainterPath, QPen
from PySide6.QtWidgets import QSizePolicy, QWidget

from . import komponen as ui
from . import tema


def _angka(v):
    if v is None:
        return ""
    s = f"{v:,.3f}".rstrip("0").rstrip(".")
    return s.replace(",", "_").replace(".", ",").replace("_", ".")


class GrafikJadwal(QWidget):
    TINGGI_BARIS = 22
    TINGGI_KEPALA = 34
    LEBAR_URAIAN = 250
    LEBAR_BOBOT = 58
    MIN_KOLOM = 38
    SUMBU = 44  # sumbu persen kanan

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self._baris, self._minggu, self._label = [], [], []
        self._ren_per, self._ren_kum, self._real_kum = [], [], None
        self._judul = ""
        ui.daftar_penyegar(self)

    def segarkan_tema(self):
        self.update()

    def atur_data(self, baris, minggu, label, ren_per, ren_kum, real_kum=None, judul=""):
        """baris: [{jenis, no, uraian, bobot, porsi {minggu: bobot}}]; minggu: [no]; label: teks kepala kolom."""
        self._baris = [b for b in baris if b["jenis"] in ("grup", "subgrup", "item", "subitem")]
        self._minggu, self._label = list(minggu), list(label)
        self._ren_per, self._ren_kum = list(ren_per), list(ren_kum)
        self._real_kum = list(real_kum) if real_kum is not None else None
        self._judul = judul
        n_bawah = 2 + (2 if self._real_kum is not None else 0)
        h = 30 + self.TINGGI_KEPALA + len(self._baris) * self.TINGGI_BARIS + n_bawah * self.TINGGI_BARIS + 10
        self.setFixedHeight(max(160, h))
        self.setMinimumWidth(self.LEBAR_URAIAN + self.LEBAR_BOBOT + self.SUMBU + self.MIN_KOLOM * max(1, len(minggu)))
        self.update()

    def paintEvent(self, _ev):  # noqa: C901
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        w = self.width()
        c_bg, c_teks, c_redup = QColor(tema.warna("KARTU")), QColor(tema.warna("TEKS")), QColor(tema.warna("REDUP"))
        c_garis, c_kepala = QColor(tema.warna("GARIS")), QColor(tema.warna("HEADER_TABEL"))
        c_batang, c_batang_t = QColor(tema.warna("AKSEN_LEMBUT")), QColor(tema.warna("AKSEN"))
        c_ren, c_real = QColor(tema.warna("AKSEN")), QColor(tema.warna("SUKSES"))
        c_bahaya = QColor(tema.warna("BAHAYA"))
        p.fillRect(self.rect(), c_bg)
        n = len(self._minggu)
        if not n:
            p.setPen(c_redup)
            p.drawText(self.rect(), Qt.AlignmentFlag.AlignCenter, "Minggu jadwal belum ada")
            return
        y0 = 30
        p.setPen(c_teks)
        p.setFont(tema.huruf(12, True))
        p.drawText(4, 4, w - 8, 22, Qt.AlignmentFlag.AlignVCenter, self._judul)
        x_ur, x_bb = 0, self.LEBAR_URAIAN
        x_mg = x_bb + self.LEBAR_BOBOT
        lebar_mg = max(self.MIN_KOLOM, (w - x_mg - self.SUMBU) / n)
        x_akhir = x_mg + lebar_mg * n
        RH, KH = self.TINGGI_BARIS, self.TINGGI_KEPALA
        # kepala
        p.fillRect(QRectF(0, y0, x_akhir, KH), c_kepala)
        p.setFont(tema.huruf(10, True))
        p.setPen(c_redup)
        p.drawText(QRectF(x_ur + 8, y0, x_bb - 8, KH), Qt.AlignmentFlag.AlignVCenter, "URAIAN PEKERJAAN")
        p.drawText(QRectF(x_bb, y0, self.LEBAR_BOBOT - 6, KH),
                   Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignRight, "BOBOT")
        for i, lb in enumerate(self._label):
            p.drawText(QRectF(x_mg + i * lebar_mg, y0, lebar_mg, KH), Qt.AlignmentFlag.AlignCenter, lb)
        # baris pekerjaan
        y_isi = y0 + KH
        fm = QFontMetrics(tema.huruf(10))
        for r, b in enumerate(self._baris):
            y = y_isi + r * RH
            judul = b["jenis"] in ("grup", "subgrup")
            p.setPen(QPen(c_garis, 1))
            p.drawLine(0, int(y + RH), int(x_akhir), int(y + RH))
            p.setFont(tema.huruf(10, judul))
            p.setPen(c_teks)
            ur = (f"{b.get('no') or ''}  " if judul else ("    – " if b["jenis"] == "subitem" else "  ")) + \
                (b.get("uraian") or "")
            ur = fm.elidedText(ur, Qt.TextElideMode.ElideRight, x_bb - 14)
            p.drawText(QRectF(x_ur + 8, y, x_bb - 10, RH), Qt.AlignmentFlag.AlignVCenter, ur)
            if judul:
                continue
            p.setPen(c_redup)
            p.drawText(QRectF(x_bb, y, self.LEBAR_BOBOT - 6, RH),
                       Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignRight, _angka(b.get("bobot")))
            porsi = b.get("porsi") or {}
            for i, mg in enumerate(self._minggu):
                v = porsi.get(str(mg))
                if not v:
                    continue
                kiri = porsi.get(str(self._minggu[i - 1])) if i else None
                kanan = porsi.get(str(self._minggu[i + 1])) if i + 1 < n else None
                xa = x_mg + i * lebar_mg + (0 if kiri else 3)
                xb = x_mg + (i + 1) * lebar_mg - (0 if kanan else 3)
                p.setPen(Qt.PenStyle.NoPen)
                p.setBrush(c_batang)
                p.drawRect(QRectF(xa, y + 4, xb - xa, RH - 8))
                p.setPen(c_batang_t)
                p.setFont(tema.huruf(9, True))
                if lebar_mg >= 34:
                    p.drawText(QRectF(x_mg + i * lebar_mg, y, lebar_mg, RH), Qt.AlignmentFlag.AlignCenter,
                               _angka(v))
        y_bawah = y_isi + len(self._baris) * RH
        # garis kolom minggu
        p.setPen(QPen(c_garis, 1))
        for i in range(n + 1):
            x = x_mg + i * lebar_mg
            p.drawLine(int(x), int(y0), int(x), int(y_bawah))
        p.drawLine(int(x_bb), int(y0), int(x_bb), int(y_bawah))
        # kurva S di atas bidang jadwal (0 % = bawah, 100 % = atas bidang baris)
        atas, bawah = y_isi + 2, y_bawah - 2

        def ty(v):
            return bawah - (bawah - atas) * max(0.0, min(v, 105.0)) / 100.0

        p.setFont(tema.huruf(9))
        for v in (0, 25, 50, 75, 100):
            y = ty(v)
            p.setPen(QPen(c_garis, 1, Qt.PenStyle.DotLine))
            p.drawLine(int(x_mg), int(y), int(x_akhir), int(y))
            p.setPen(c_redup)
            p.drawText(QRectF(x_akhir + 4, y - 8, self.SUMBU - 6, 16), Qt.AlignmentFlag.AlignVCenter, f"{v}%")

        def garis(nilai, warna, putus):
            titik = [(x_mg, ty(0))] + [(x_mg + (i + 1) * lebar_mg, ty(v)) for i, v in enumerate(nilai)]
            pen = QPen(warna, 2.4)
            if putus:
                pen.setStyle(Qt.PenStyle.DashLine)
            p.setPen(pen)
            p.setBrush(Qt.BrushStyle.NoBrush)
            path = QPainterPath()
            path.moveTo(*titik[0])
            for x, y in titik[1:]:
                path.lineTo(x, y)
            p.drawPath(path)
            p.setBrush(warna)
            p.setPen(Qt.PenStyle.NoPen)
            for x, y in titik[1:]:
                p.drawEllipse(QRectF(x - 3, y - 3, 6, 6))

        garis(self._ren_kum, c_ren, True)
        if self._real_kum:
            garis(self._real_kum, c_real, False)
        # baris bawah
        baris_bawah = [("RENCANA / MINGGU", self._ren_per, c_teks), ("RENCANA KUMULATIF", self._ren_kum, c_ren)]
        if self._real_kum is not None:
            dev = [r - k for r, k in zip(self._real_kum, self._ren_kum)]
            baris_bawah += [("REALISASI KUMULATIF", self._real_kum, c_real), ("DEVIASI", dev, None)]
        for j, (lb, nilai, warna) in enumerate(baris_bawah):
            y = y_bawah + j * RH
            p.fillRect(QRectF(0, y, x_akhir, RH), c_kepala)
            p.setFont(tema.huruf(9, True))
            p.setPen(c_redup)
            p.drawText(QRectF(8, y, x_mg - 12, RH), Qt.AlignmentFlag.AlignVCenter, lb)
            for i, v in enumerate(nilai):
                p.setPen(warna if warna is not None else (c_real if v >= 0 else c_bahaya))
                t = ("+" if warna is None and v > 0 else "") + _angka(round(v, 3))
                p.drawText(QRectF(x_mg + i * lebar_mg, y, lebar_mg, RH), Qt.AlignmentFlag.AlignCenter, t)
        # legenda
        p.setFont(tema.huruf(10))
        lx = w - 260
        for k, (nm, warna, putus) in enumerate((("Rencana", c_ren, True), ("Realisasi", c_real, False))):
            if nm == "Realisasi" and self._real_kum is None:
                continue
            x = lx + k * 120
            pen = QPen(warna, 2.4)
            if putus:
                pen.setStyle(Qt.PenStyle.DashLine)
            p.setPen(pen)
            p.drawLine(int(x), 15, int(x + 24), 15)
            p.setPen(c_teks)
            p.drawText(int(x + 30), 4, 90, 22, Qt.AlignmentFlag.AlignVCenter, nm)
