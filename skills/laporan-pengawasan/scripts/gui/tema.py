#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Sistem tema & palet warna bergaya iOS / Apple HIG untuk PySide6 (mode Terang & Gelap).
Menghasilkan QSS bersih untuk seluruh kontrol Qt agar animasi, scrolling, dan sudut membulat tampil halus.
"""
import os

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QFont, QPalette
from PySide6.QtWidgets import QApplication

HURUF = "Segoe UI"

# Palet (Terang, Gelap)
PALET = {
    "BG": ("#F2F2F7", "#000000"),
    "PANEL": ("#F9F9FB", "#1C1C1E"),
    "KARTU": ("#FFFFFF", "#1C1C1E"),
    "KARTU_2": ("#F2F2F7", "#2C2C2E"),
    "GARIS": ("#E5E5EA", "#38383A"),
    "TEKS": ("#1C1C1E", "#FFFFFF"),
    "REDUP": ("#6E6E73", "#98989D"),
    "AKSEN": ("#007AFF", "#0A84FF"),
    "AKSEN_HOVER": ("#0062CC", "#409CFF"),
    "AKSEN_LEMBUT": ("#E8F2FF", "#162A45"),
    "SEKUNDER_HOVER": ("#E5E5EA", "#2C2C2E"),
    "SUKSES": ("#34C759", "#30D158"),
    "SUKSES_LEMBUT": ("#EAF9EE", "#14331D"),
    "PERINGATAN": ("#FF9500", "#FF9F0A"),
    "PERINGATAN_LEMBUT": ("#FFF4E5", "#3B280E"),
    "BAHAYA": ("#FF3B30", "#FF453A"),
    "BAHAYA_LEMBUT": ("#FFECEB", "#3D1715"),
    "UNGU": ("#5856D6", "#5E5CE6"),
    "UNGU_LEMBUT": ("#EFEFFE", "#1F1E42"),
    "TEAL": ("#00C7BE", "#64D2FF"),
    "TEAL_LEMBUT": ("#E6FAF9", "#123036"),
    "HEADER_TABEL": ("#F5F5F7", "#242426"),
    "LOG_BG": ("#F5F5F8", "#121214"),
}

_MODE = "Light"


def mode_aktif():
    return _MODE


def apakah_gelap(mode=None):
    m = mode or _MODE
    if m == "Dark":
        return True
    if m == "Light":
        return False
    app = QApplication.instance()
    if app is not None:
        try:
            return app.styleHints().colorScheme() == Qt.ColorScheme.Dark
        except Exception:
            pass
    return False


def warna(kunci_atau_pasangan, mode=None):
    """Ambil hex warna aktif berdasarkan mode Terang/Gelap."""
    if isinstance(kunci_atau_pasangan, str) and kunci_atau_pasangan in PALET:
        pasangan = PALET[kunci_atau_pasangan]
    elif isinstance(kunci_atau_pasangan, (tuple, list)):
        pasangan = kunci_atau_pasangan
    else:
        return str(kunci_atau_pasangan)
    return pasangan[1] if apakah_gelap(mode) else pasangan[0]


def huruf(ukuran=13, tebal=False, keluarga=HURUF):
    f = QFont(keluarga)
    f.setPixelSize(int(ukuran))
    f.setWeight(QFont.Weight.DemiBold if tebal else QFont.Weight.Normal)
    return f


def qss(mode=None):
    """Bangun stylesheet QSS bergaya iOS untuk QApplication."""
    g = apakah_gelap(mode)
    idx = 1 if g else 0
    c = {k: v[idx] for k, v in PALET.items()}
    return f"""
    * {{
        font-family: "{HURUF}", "SF Pro Text", sans-serif;
        outline: none;
    }}
    QMainWindow, QDialog {{
        background-color: {c["BG"]};
        color: {c["TEKS"]};
    }}
    QWidget#transparan {{
        background-color: transparent;
    }}
    QFrame#sidebar {{
        background-color: {c["PANEL"]};
        border: none;
        border-right: 1px solid {c["GARIS"]};
    }}
    QFrame#kartu {{
        background-color: {c["KARTU"]};
        border: 1px solid {c["GARIS"]};
        border-radius: 16px;
    }}
    QFrame#kartu_lembut {{
        background-color: {c["KARTU_2"]};
        border: 1px solid {c["GARIS"]};
        border-radius: 12px;
    }}
    QFrame#kartu_klik {{
        background-color: {c["KARTU_2"]};
        border: 1px solid {c["GARIS"]};
        border-radius: 14px;
    }}
    QFrame#kartu_klik:hover {{
        border: 1px solid {c["AKSEN"]};
        background-color: {c["KARTU"]};
    }}
    QFrame#segmen_track {{
        background-color: {c["KARTU_2"]};
        border: 1px solid {c["GARIS"]};
        border-radius: 10px;
    }}
    QFrame#garis_h {{
        background-color: {c["GARIS"]};
        min-height: 1px;
        max-height: 1px;
        border: none;
    }}
    QFrame#garis_v {{
        background-color: {c["GARIS"]};
        min-width: 1px;
        max-width: 1px;
        border: none;
    }}
    QLabel {{
        color: {c["TEKS"]};
        background-color: transparent;
        font-size: 13px;
    }}
    QLabel#judul_besar {{
        font-size: 25px;
        font-weight: 700;
        color: {c["TEKS"]};
    }}
    QLabel#subjudul {{
        font-size: 13px;
        color: {c["REDUP"]};
    }}
    QLabel#seksi {{
        font-size: 11px;
        font-weight: 700;
        color: {c["REDUP"]};
        letter-spacing: 0.5px;
    }}
    QLabel#kecil {{
        font-size: 11px;
        color: {c["REDUP"]};
    }}
    QLabel#sub {{
        font-size: 12px;
        color: {c["REDUP"]};
    }}
    QPushButton {{
        background-color: {c["KARTU"]};
        color: {c["TEKS"]};
        border: 1px solid {c["GARIS"]};
        border-radius: 10px;
        padding: 7px 14px;
        font-size: 13px;
        font-weight: 500;
        min-height: 20px;
    }}
    QPushButton:hover {{
        background-color: {c["SEKUNDER_HOVER"]};
    }}
    QPushButton:pressed {{
        background-color: {c["GARIS"]};
    }}
    QPushButton:disabled {{
        color: {c["REDUP"]};
        background-color: {c["KARTU_2"]};
        border-color: {c["GARIS"]};
    }}
    QPushButton[gaya="aksi"] {{
        background-color: {c["AKSEN"]};
        color: #FFFFFF;
        border: none;
        font-weight: 600;
        padding: 8px 16px;
    }}
    QPushButton[gaya="aksi"]:hover {{
        background-color: {c["AKSEN_HOVER"]};
    }}
    QPushButton[gaya="aksi"]:disabled {{
        background-color: {c["GARIS"]};
        color: {c["REDUP"]};
    }}
    QPushButton[gaya="lembut"] {{
        background-color: {c["AKSEN_LEMBUT"]};
        color: {c["AKSEN"]};
        border: none;
        font-weight: 600;
    }}
    QPushButton[gaya="lembut"]:hover {{
        background-color: {c["AKSEN"]};
        color: #FFFFFF;
    }}
    QPushButton[gaya="bahaya"] {{
        background-color: {c["BAHAYA_LEMBUT"]};
        color: {c["BAHAYA"]};
        border: none;
        font-weight: 600;
    }}
    QPushButton[gaya="bahaya"]:hover {{
        background-color: {c["BAHAYA"]};
        color: #FFFFFF;
    }}
    QPushButton[gaya="peringatan"] {{
        background-color: {c["PERINGATAN"]};
        color: #FFFFFF;
        border: none;
        font-weight: 600;
    }}
    QPushButton[gaya="nav"] {{
        background-color: transparent;
        color: {c["TEKS"]};
        border: none;
        border-radius: 10px;
        padding: 9px 14px;
        text-align: left;
        font-size: 13px;
        font-weight: 600;
    }}
    QPushButton[gaya="nav"]:hover {{
        background-color: {c["SEKUNDER_HOVER"]};
    }}
    QPushButton[gaya="nav"][aktif="true"] {{
        background-color: {c["AKSEN_LEMBUT"]};
        color: {c["AKSEN"]};
    }}
    QPushButton[gaya="segmen"] {{
        background-color: transparent;
        color: {c["REDUP"]};
        border: none;
        border-radius: 7px;
        padding: 5px 12px;
        font-size: 12px;
        font-weight: 600;
        min-height: 18px;
    }}
    QPushButton[gaya="segmen"]:hover {{
        color: {c["TEKS"]};
    }}
    QPushButton[gaya="segmen"]:checked {{
        background-color: {c["KARTU"]};
        color: {c["TEKS"]};
        border: 1px solid {c["GARIS"]};
    }}
    QPushButton[gaya="lipat_header"] {{
        background-color: transparent;
        border: none;
        text-align: left;
        padding: 10px 14px;
        font-size: 13px;
        font-weight: 600;
        color: {c["TEKS"]};
    }}
    QPushButton[gaya="judul_klik"] {{
        background-color: transparent;
        border: none;
        text-align: left;
        padding: 1px 0px;
        font-size: 13px;
        font-weight: 700;
        color: {c["TEKS"]};
    }}
    QPushButton[gaya="judul_klik"]:hover {{
        color: {c["AKSEN"]};
    }}
    QPushButton[gaya="judul_klik"]:disabled {{
        color: {c["REDUP"]};
    }}
    QLineEdit, QSpinBox, QDoubleSpinBox, QComboBox, QPlainTextEdit, QTextEdit {{
        background-color: {c["KARTU_2"]};
        color: {c["TEKS"]};
        border: 1px solid {c["GARIS"]};
        border-radius: 10px;
        padding: 6px 10px;
        font-size: 13px;
        selection-background-color: {c["AKSEN"]};
        selection-color: #FFFFFF;
    }}
    QLineEdit:focus, QSpinBox:focus, QComboBox:focus, QPlainTextEdit:focus, QTextEdit:focus {{
        border: 1px solid {c["AKSEN"]};
        background-color: {c["KARTU"]};
    }}
    QComboBox::drop-down {{
        border: none;
        width: 24px;
    }}
    QComboBox QAbstractItemView {{
        background-color: {c["KARTU"]};
        color: {c["TEKS"]};
        border: 1px solid {c["GARIS"]};
        border-radius: 10px;
        selection-background-color: {c["AKSEN_LEMBUT"]};
        selection-color: {c["AKSEN"]};
        padding: 4px;
    }}
    QCheckBox, QRadioButton {{
        color: {c["TEKS"]};
        spacing: 8px;
        font-size: 13px;
        background-color: transparent;
    }}
    QCheckBox::indicator {{
        width: 18px;
        height: 18px;
        border-radius: 5px;
        border: 2px solid {c["REDUP"]};
        background-color: transparent;
    }}
    QCheckBox::indicator:checked {{
        background-color: {c["AKSEN"]};
        border-color: {c["AKSEN"]};
        image: url({_gambar_centang()});
    }}
    QCheckBox::indicator:disabled {{
        border-color: {c["GARIS"]};
    }}
    QRadioButton::indicator {{
        width: 17px;
        height: 17px;
        border-radius: 9px;
        border: 2px solid {c["REDUP"]};
        background-color: transparent;
    }}
    QRadioButton::indicator:checked {{
        border: 5px solid {c["AKSEN"]};
        background-color: #FFFFFF;
    }}
    QTableWidget, QTreeWidget {{
        background-color: {c["KARTU"]};
        alternate-background-color: {c["KARTU_2"]};
        color: {c["TEKS"]};
        border: 1px solid {c["GARIS"]};
        border-radius: 12px;
        gridline-color: {c["GARIS"]};
        selection-background-color: {c["AKSEN"]};
        selection-color: #FFFFFF;
        font-size: 12px;
    }}
    QTableWidget::item, QTreeWidget::item {{
        padding: 5px 8px;
        border-bottom: 1px solid {c["GARIS"]};
    }}
    QHeaderView::section {{
        background-color: {c["HEADER_TABEL"]};
        color: {c["REDUP"]};
        border: none;
        border-bottom: 1px solid {c["GARIS"]};
        padding: 7px 10px;
        font-size: 11px;
        font-weight: 700;
    }}
    QScrollArea {{
        background-color: transparent;
        border: none;
    }}
    QScrollBar:vertical {{
        background: transparent;
        width: 10px;
        margin: 2px;
    }}
    QScrollBar::handle:vertical {{
        background: {c["GARIS"]};
        min-height: 30px;
        border-radius: 4px;
    }}
    QScrollBar::handle:vertical:hover {{
        background: {c["REDUP"]};
    }}
    QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{
        height: 0px;
    }}
    QScrollBar:horizontal {{
        background: transparent;
        height: 10px;
        margin: 2px;
    }}
    QScrollBar::handle:horizontal {{
        background: {c["GARIS"]};
        min-width: 30px;
        border-radius: 4px;
    }}
    QScrollBar::handle:horizontal:hover {{
        background: {c["REDUP"]};
    }}
    QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {{
        width: 0px;
    }}
    QProgressBar {{
        background-color: {c["GARIS"]};
        border: none;
        border-radius: 3px;
        max-height: 6px;
        min-height: 6px;
        text-align: center;
    }}
    QProgressBar::chunk {{
        background-color: {c["AKSEN"]};
        border-radius: 3px;
    }}
    QPlainTextEdit#log_box {{
        background-color: {c["LOG_BG"]};
        color: {c["TEKS"]};
        border: 1px solid {c["GARIS"]};
        border-radius: 10px;
        font-family: "Consolas", "Cascadia Mono", monospace;
        font-size: 12px;
        padding: 8px;
    }}
    """


_CENTANG = None


def _gambar_centang():
    """PNG tanda centang putih (dibuat sekali di folder sementara) untuk QCheckBox::indicator:checked."""
    global _CENTANG
    if _CENTANG and os.path.exists(_CENTANG):
        return _CENTANG
    try:
        import tempfile
        from PySide6.QtCore import QPointF, Qt as _Qt
        from PySide6.QtGui import QGuiApplication, QPainter, QPen, QPixmap
        if QGuiApplication.instance() is None:
            return ""
        pm = QPixmap(36, 36)
        pm.fill(_Qt.GlobalColor.transparent)
        p = QPainter(pm)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        pen = QPen(QColor("#FFFFFF"), 5)
        pen.setCapStyle(_Qt.PenCapStyle.RoundCap)
        pen.setJoinStyle(_Qt.PenJoinStyle.RoundJoin)
        p.setPen(pen)
        from PySide6.QtGui import QPainterPath
        jalur = QPainterPath(QPointF(8, 19))
        jalur.lineTo(QPointF(15, 26))
        jalur.lineTo(QPointF(28, 10))
        p.drawPath(jalur)
        p.end()
        path = os.path.join(tempfile.gettempdir(), "civil_ai_centang.png")
        pm.save(path, "PNG")
        _CENTANG = path.replace("\\", "/")
        return _CENTANG
    except Exception:  # noqa: BLE001
        return ""


def terapkan_tema(mode=None):
    """Terapkan tema Terang/Gelap/Sistem ke QApplication yang sedang berjalan."""
    global _MODE
    if mode:
        _MODE = mode
    app = QApplication.instance()
    if app is None:
        return
    g = apakah_gelap(_MODE)
    pal = QPalette()
    pal.setColor(QPalette.ColorRole.Window, QColor(warna("BG", _MODE)))
    pal.setColor(QPalette.ColorRole.WindowText, QColor(warna("TEKS", _MODE)))
    pal.setColor(QPalette.ColorRole.Base, QColor(warna("KARTU", _MODE)))
    pal.setColor(QPalette.ColorRole.AlternateBase, QColor(warna("KARTU_2", _MODE)))
    pal.setColor(QPalette.ColorRole.Text, QColor(warna("TEKS", _MODE)))
    pal.setColor(QPalette.ColorRole.Button, QColor(warna("KARTU", _MODE)))
    pal.setColor(QPalette.ColorRole.ButtonText, QColor(warna("TEKS", _MODE)))
    pal.setColor(QPalette.ColorRole.Highlight, QColor(warna("AKSEN", _MODE)))
    pal.setColor(QPalette.ColorRole.HighlightedText, QColor("#FFFFFF"))
    for peran, kunci in ((QPalette.ColorRole.ToolTipBase, "KARTU"), (QPalette.ColorRole.ToolTipText, "TEKS"),
                         (QPalette.ColorRole.PlaceholderText, "REDUP"), (QPalette.ColorRole.BrightText, "TEKS"),
                         (QPalette.ColorRole.Link, "AKSEN"), (QPalette.ColorRole.Light, "KARTU"),
                         (QPalette.ColorRole.Midlight, "KARTU_2"), (QPalette.ColorRole.Mid, "GARIS"),
                         (QPalette.ColorRole.Dark, "GARIS"), (QPalette.ColorRole.Shadow, "GARIS")):
        pal.setColor(peran, QColor(warna(kunci, _MODE)))
    for peran in (QPalette.ColorRole.WindowText, QPalette.ColorRole.Text, QPalette.ColorRole.ButtonText):
        pal.setColor(QPalette.ColorGroup.Disabled, peran, QColor(warna("REDUP", _MODE)))
    # Windows mode gelap + tema Terang (atau sebaliknya): gaya bawaan Windows 11 memakai warna sistem untuk
    # kontrol yang tidak diatur QSS (teks putih di latar terang). Skema warna aplikasi dipaksa sesuai tema dan
    # gaya Fusion dipakai karena selalu mengikuti palet aplikasi.
    try:
        from PySide6.QtCore import Qt as _Qt
        app.styleHints().setColorScheme(_Qt.ColorScheme.Dark if g else _Qt.ColorScheme.Light)
    except Exception:  # noqa: BLE001  (Qt < 6.8)
        pass
    if (app.style().name() or "").lower() != "fusion":
        app.setStyle("Fusion")
    app.setPalette(pal)
    app.setStyleSheet(qss(_MODE))
    app.setProperty("mode_gelap", g)
