#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
GUI Civil AI Workspace (PySide6 / Qt6 bergaya iOS):
Sidebar Beranda / Laporan Pengawasan / Laporan Fisik / Estimasi RAB, mode Terang/Gelap/Sistem.

Jalankan: klik dua kali "Buka GUI.bat", atau  pythonw scripts/gui_laporan.py
"""
import datetime as dt
import io
import json
import os
import queue
import re
import shutil
import subprocess
import sys
import threading
import urllib.request

from PySide6.QtCore import Qt, QTimer, Signal
from PySide6.QtGui import QColor, QPixmap, QTextCharFormat, QTextCursor
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMainWindow,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QStackedWidget,
    QTableWidget,
    QVBoxLayout,
    QWidget,
)

FROZEN = getattr(sys, "frozen", False)
if FROZEN:
    HERE = SKILL_DIR = getattr(sys, "_MEIPASS", os.path.dirname(sys.executable))
else:
    HERE = os.path.dirname(os.path.abspath(__file__))
    SKILL_DIR = os.path.dirname(HERE)
sys.path.insert(0, HERE)

import buat_laporan as bl  # noqa: E402
import ui  # noqa: E402
from gui.dialog_fisik import JendelaCCO, JendelaKurvaS, JendelaLengkap, JendelaMasukan  # noqa: E402
from gui.dialog_proyek import DialogPeriode, DialogProyek, DialogSetupPengawasan, JendelaFoto, JendelaUpdate  # noqa: E402
from gui.proyek_fisik import GudangFisik, KUNCI_FISIK, URUTAN_TAHAP, deteksi_tahap_excel, ringkas_tahap  # noqa: E402
from gui.panel_fisik import BarDataFisik, KonteksFisik, PanelKurva, PanelMingguan  # noqa: E402
from gui.editor_fisik import PanelCCO, PanelJadwal, PanelKontrak, PanelOutput, PanelRAB, WizardProyekFisik  # noqa: E402
from gui.tabel_fisik import PanelBulanan, PanelMC0, PanelMC100  # noqa: E402
from gui.harian_fisik import PanelHarian  # noqa: E402


def _versi():
    try:
        with open(os.path.join(SKILL_DIR, "VERSION"), encoding="utf-8") as f:
            return f.read().strip()
    except Exception:
        return "?"


VERSI = _versi()
OLLAMA_URL = "http://localhost:11434"
TANPA_AI = "Tanpa AI (kalimat baku)"
MODEL_SARAN = ["qwen3:4b-instruct", "qwen3:8b", "qwen3:4b"]
FISIK_DEFAULT = r"G:\My Drive\LAPORAN PENGAWASAN\DATA FISIK"
IS_WIN = sys.platform.startswith("win")
RE_ANSI = re.compile(r"\x1b\[[0-9;?]*[A-Za-z]")

if IS_WIN:
    APP_HOME = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "laporan-pengawasan")
else:
    APP_HOME = os.path.join(os.path.expanduser("~"), ".config", "laporan-pengawasan")
CFG_PATH = os.path.join(APP_HOME, "gui.json")
DATA_APP = os.path.join(APP_HOME, "data")

FIELD_KONTRAK = [
    ("Pemberi Tugas", "pemberi_tugas", "Dinas / OPD"),
    ("Pekerjaan", "pekerjaan", "nama paket jasa pengawasan"),
    ("Lokasi", "lokasi", "kosong = dari laporan fisik"),
    ("Tahun Anggaran", "tahun", "mis. 2026"),
    ("Konsultan Pengawas", "konsultan", "mis. CV. Nama Konsultan"),
    ("No. SPK", "no_spk", "SPK konsultan"),
    ("Tanggal SPK", "tgl_spk", "format: 05 Juni 2026"),
    ("Nilai Kontrak", "nilai_spk", "mis. Rp 15.000.000"),
    ("Kota", "kota", "tempat ttd; kosong = dari lokasi"),
]
LOGO = [
    ("Logo perusahaan", "logo_perusahaan", "Logo konsultan: laporan mingguan & cover PPT"),
    ("Logo / kop OPD", "logo_opd", "Kop dinas: laporan mingguan, cover & pembatas"),
    ("Tanda tangan", "tanda tangan direktur", "Tanda tangan + stempel direktur: Kata Pengantar"),
]
GAMBAR_PAKET = [("1_denah", "Denah"), ("2_tampak", "Tampak"), ("3_potongan", "Potongan"), ("peta_lokasi", "Peta")]

PROYEK_DIR = os.path.join(DATA_APP, "proyek")
PROYEK_FISIK_DIR = os.path.join(DATA_APP, "proyek_fisik")


def df_perlu_simpan(data):
    import data_fisik
    return data_fisik.perlu_simpan_excel(data)
KUNCI_PROYEK = ("kontrak", "logo", "catatan", "kendala", "fisik", "fisik_file", "output", "mode_paket",
                "periode_minggu", "periode_bulan", "pilih_mingguan", "pilih_bulanan", "format", "tanpa_pdf",
                "riwayat", "gambar", "excel_hasil", "akhir_n_real")


# ------------------------------------------------------------------ util & proyek
def muat_cfg():
    try:
        with open(CFG_PATH, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def simpan_cfg(cfg):
    try:
        os.makedirs(APP_HOME, exist_ok=True)
        with open(CFG_PATH, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def _baca_json(path, bawaan=None):
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except Exception:  # noqa: BLE001
        return {} if bawaan is None else bawaan


def baca_proyek(pid):
    return _baca_json(os.path.join(PROYEK_DIR, pid, "proyek.json"))


def tulis_proyek(pid, data):
    d = os.path.join(PROYEK_DIR, pid)
    os.makedirs(d, exist_ok=True)
    tmp = os.path.join(d, "proyek.json.tmp")
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    os.replace(tmp, os.path.join(d, "proyek.json"))


def daftar_proyek():
    hasil = []
    if os.path.isdir(PROYEK_DIR):
        for pid in os.listdir(PROYEK_DIR):
            if not os.path.isfile(os.path.join(PROYEK_DIR, pid, "proyek.json")):
                continue
            d = baca_proyek(pid)
            r = d.get("riwayat") or {}
            ex = d.get("excel_hasil") or ""
            ex_info = bl.daftar_sheet_excel(ex) if ex and os.path.isfile(ex) else {"minggu": [], "bulan": []}
            bag = []
            if ex_info["minggu"]:
                bag.append(f"Mg {rentang(ex_info['minggu'])}")
            if ex_info["bulan"]:
                bag.append(f"Bln {rentang(ex_info['bulan'])}")
            hasil.append({
                "id": pid, "nama": d.get("nama") or pid, "dibuat": d.get("dibuat", ""),
                "diubah": d.get("diubah", ""), "n_file": len(d.get("fisik_file") or []),
                "excel_hasil": ex,
                "excel_teks": " · ".join(bag) if bag else ("Ada" if ex and os.path.isfile(ex) else "Belum ada"),
                "terakhir": (f"{r.get('laporan', '')} ({r.get('waktu', '')})" if r.get("laporan") else ""),
            })
    return sorted(hasil, key=lambda x: x["diubah"], reverse=True)


def proyek_baru(nama, isi=None):
    dasar = re.sub(r"[^\w-]+", "_", nama).strip("_")[:30] or "proyek"
    pid, i = dasar, 2
    while os.path.exists(os.path.join(PROYEK_DIR, pid)):
        pid, i = f"{dasar}_{i}", i + 1
    kini = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    data = {"fisik_file": []}
    data.update(isi or {})
    data.update(nama=nama, dibuat=kini, diubah=kini)
    tulis_proyek(pid, data)
    return pid


def pindah_ke_proyek(cfg):
    isi = {k: cfg.pop(k) for k in KUNCI_PROYEK if k in cfg}
    nama = ""
    for x in isi.get("fisik_file") or []:
        nama = bl.nama_folder(os.path.dirname(x.get("path", ""))) if x.get("path") else ""
        if nama:
            break
    logo = dict(isi.get("logo") or {})
    for key in list(logo) + [k for k in ("logo_perusahaan", "logo_opd", "tanda tangan direktur") if k not in logo]:
        if not (logo.get(key) and os.path.exists(logo[key])):
            lama = bl.cari_gambar(os.path.join(DATA_APP, "src"), key)
            if lama:
                logo[key] = lama
    if logo:
        isi["logo"] = logo
    pid = proyek_baru(nama or "Proyek 1", isi)
    for nm in (bl.FORM_KONTRAK, "konfigurasi_laporan.json"):
        src = os.path.join(DATA_APP, nm)
        if os.path.isfile(src):
            shutil.move(src, os.path.join(PROYEK_DIR, pid, nm))
    return pid


def python_exe():
    exe = sys.executable
    if IS_WIN and os.path.basename(exe).lower() == "pythonw.exe":
        cand = os.path.join(os.path.dirname(exe), "python.exe")
        if os.path.exists(cand):
            return cand
    return exe


def rentang(nums):
    if not nums:
        return ""
    bag, a, b = [], nums[0], nums[0]
    for n in nums[1:]:
        if n == b + 1:
            b = n
        else:
            bag.append(f"{a}–{b}" if b > a else str(a))
            a = b = n
    bag.append(f"{a}–{b}" if b > a else str(a))
    return ", ".join(bag)


def buka(path):
    if not path or not os.path.exists(path):
        ui.peringatan(None, "Tidak Ada", f"Belum ada:\n{path}")
        return
    if IS_WIN:
        os.startfile(path)  # noqa: S606
    else:
        subprocess.Popen(["xdg-open", path])


# ------------------------------------------------------------------ proses dalam (untuk .exe)
class _PenulisAntrian(io.TextIOBase):
    def __init__(self, emit_fn):
        self.emit_fn, self.buf = emit_fn, ""

    def write(self, teks):
        self.buf += teks
        while True:
            i = next((j for j, ch in enumerate(self.buf) if ch in "\n\r"), -1)
            if i < 0:
                break
            baris, sep = self.buf[:i], self.buf[i]
            self.buf = self.buf[i + 1:]
            if baris:
                self.emit_fn(baris, sep == "\r")
        return len(teks)

    def flush(self):
        if self.buf:
            self.emit_fn(self.buf, False)
            self.buf = ""


class ProsesDalam:
    """Jalankan modul CLI di thread saat aplikasi berupa .exe."""

    def __init__(self, emit_baris, emit_selesai, modul, args, hasil):
        self.emit_baris, self.emit_selesai = emit_baris, emit_selesai
        self.modul, self.args, self.hasil = modul, args, hasil
        threading.Thread(target=self._kerja, daemon=True).start()

    def terminate(self):
        pass

    def _kerja(self):
        import traceback
        kode, com = 0, None
        lama = (sys.stdout, sys.stderr, sys.argv)
        penulis = _PenulisAntrian(self.emit_baris)
        try:
            if IS_WIN:
                try:
                    import pythoncom
                    pythoncom.CoInitialize()
                    com = pythoncom
                except Exception:  # noqa: BLE001
                    pass
            sys.stdout = sys.stderr = penulis
            sys.argv = [self.modul + ".py"] + self.args
            __import__(self.modul).main()
        except SystemExit as e:
            if isinstance(e.code, int):
                kode = e.code
            elif e.code:
                penulis.write(str(e.code) + "\n")
                kode = 1
        except Exception:  # noqa: BLE001
            penulis.write(traceback.format_exc())
            kode = 1
        finally:
            if com:
                com.CoUninitialize()
            penulis.flush()
            sys.stdout, sys.stderr, sys.argv = lama
        self.emit_selesai(kode, self.hasil)


# ------------------------------------------------------------------ jendela utama
class App(QMainWindow):
    NAV = (("dash", "⌂", "Beranda"), ("pengawasan", "▤", "Laporan Pengawasan"),
           ("fisik", "▦", "Laporan Fisik"), ("estimasi", "∑", "Estimasi RAB"))

    JUDUL = {
        "dash": ("Beranda", "Pilih modul kerja lalu pilih atau buat proyek baru."),
        "pengawasan": ("Laporan Pengawasan", "Kelola proyek pengawasan, lanjutkan laporan per minggu/bulan di 1 file Excel, atau buat Akhir & PPT."),
        "fisik": ("Laporan Fisik", "Kelola proyek laporan fisik dan lanjutkan tiap tahap dari MC-0 sampai MC-100 di file yang sama."),
        "estimasi": ("Estimasi RAB", "Susun RAB berbasis AHSP, Rekap, RAP, Kebutuhan Bahan, Jadwal & Progres."),
    }

    _sig_baris = Signal(str, bool)
    _sig_selesai = Signal(int, object)
    _sig_ai = Signal(bool, object)
    _sig_update = Signal(str, object, bool)

    def __init__(self):
        super().__init__()
        self.here = HERE
        self.skill_dir = SKILL_DIR
        self.data_app = DATA_APP
        self.cfg = muat_cfg()
        self._siapkan_proyek()
        self.gudang_fisik = GudangFisik(PROYEK_FISIK_DIR)
        self.fisik_pid = None
        self.fisik_data = {}
        self._siapkan_proyek_fisik()
        self.proses = None
        self._antrean = []
        self._riwayat = None
        self._meta_proses = None
        self.file_terakhir = ""
        self.baris_progres = False
        self.tombol, self.tombol_fisik = [], []
        self.paket = []
        self.estimasi = None
        self.halaman = "dash"
        self.q = queue.Queue()

        ui.IKON.update(ico=os.path.join(SKILL_DIR, "src", "ikon.ico"),
                       png=os.path.join(SKILL_DIR, "src", "ikon.png"))
        ui.pasang_ikon(self)
        self.setWindowTitle(f"Civil AI Workspace v{VERSI}")
        self.resize(1260, 860)
        self.setMinimumSize(1020, 680)

        ui.terapkan_tema(self.cfg.get("tema", "Light"))
        self._bangun()

        self._sig_baris.connect(self._baris)
        self._sig_selesai.connect(self._selesai)
        self._sig_ai.connect(self._status_ai)
        self._sig_update.connect(self._hasil_cek_update)

        QTimer.singleShot(250, self.cek_ollama)
        QTimer.singleShot(2500, lambda: (__import__("pembaru").bersihkan_sisa(), self.cek_update(diam=True)))

    def ganti_tema(self, nilai):
        mode = {"Terang": "Light", "Gelap": "Dark", "Sistem": "System"}[nilai]
        self.cfg["tema"] = mode
        ui.terapkan_tema(mode)
        ui.segarkan_semua()
        if hasattr(self, "tv"):
            self._segarkan_warna_paket()

    # ------------------------------------------------------------ susunan utama
    def _bangun(self):
        akar = QWidget()
        akar_lay = QHBoxLayout(akar)
        akar_lay.setContentsMargins(0, 0, 0, 0)
        akar_lay.setSpacing(0)
        self.setCentralWidget(akar)

        # ---- Sidebar iPadOS / macOS
        sb = QFrame()
        sb.setObjectName("sidebar")
        sb.setFixedWidth(228)
        sbl = QVBoxLayout(sb)
        sbl.setContentsMargins(14, 22, 14, 16)
        sbl.setSpacing(4)

        merek = QHBoxLayout()
        merek.setContentsMargins(6, 0, 6, 14)
        merek.setSpacing(10)
        logo_lbl = QLabel()
        pm = QPixmap(ui.IKON["png"]) if ui.IKON.get("png") else QPixmap()
        if not pm.isNull():
            logo_lbl.setPixmap(pm.scaled(38, 38, Qt.AspectRatioMode.KeepAspectRatio,
                                         Qt.TransformationMode.SmoothTransformation))
            logo_lbl.setFixedSize(38, 38)
        else:
            logo_lbl = ui.LencanaIkon("◆", "AKSEN", "KARTU", 38)
        tt = QVBoxLayout()
        tt.setSpacing(0)
        t1 = QLabel("Civil AI")
        t1.setStyleSheet("font-size: 17px; font-weight: 700;")
        t2 = QLabel("Workspace")
        t2.setObjectName("kecil")
        tt.addWidget(t1)
        tt.addWidget(t2)
        merek.addWidget(logo_lbl)
        merek.addLayout(tt, 1)
        sbl.addLayout(merek)

        l_menu = QLabel("RUANG KERJA")
        l_menu.setObjectName("seksi")
        l_menu.setContentsMargins(8, 2, 8, 4)
        sbl.addWidget(l_menu)

        self.nav = {}
        for key, ikon, teks in self.NAV:
            b = QPushButton(f"  {ikon}   {teks}")
            b.setProperty("gaya", "nav")
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.clicked.connect(lambda _=False, k=key: self.tampil(k))
            sbl.addWidget(b)
            self.nav[key] = b

        sbl.addStretch(1)
        sbl.addWidget(ui.garis("h"))
        sbl.addSpacing(8)

        self.info_update = None
        self.b_update = ui.buat_tombol("⬆  Update tersedia", self.perbarui, gaya="peringatan")
        self.b_update.setVisible(False)
        sbl.addWidget(self.b_update)

        l_tamp = QLabel("TAMPILAN")
        l_tamp.setObjectName("seksi")
        l_tamp.setContentsMargins(4, 4, 4, 2)
        sbl.addWidget(l_tamp)
        self.seg_tema = ui.SegmenPilihan(["Terang", "Gelap", "Sistem"], padat=True)
        self.seg_tema.set_teks({"Light": "Terang", "Dark": "Gelap", "System": "Sistem"}.get(
            self.cfg.get("tema", "Light"), "Terang"))
        self.seg_tema.berubah.connect(lambda _i, txt: self.ganti_tema(txt))
        sbl.addWidget(self.seg_tema)

        import pembaru
        bd = pembaru.build_sendiri()
        teks_v = f"v{VERSI}" + (f" · build {bd['build']}" if bd["build"] else " · sumber")
        self.l_versi = QLabel(teks_v)
        self.l_versi.setObjectName("kecil")
        self.l_versi.setContentsMargins(4, 8, 4, 2)
        sbl.addWidget(self.l_versi)

        bu = QHBoxLayout()
        bu.setSpacing(6)
        b_cek = ui.buat_tombol("Cek Update", lambda: self.cek_update(diam=False))
        b_cek.setStyleSheet("padding: 5px 10px; font-size: 11px;")
        self.cb_cek_update = QCheckBox("Auto")
        self.cb_cek_update.setChecked(self.cfg.get("cek_update", True))
        self.cb_cek_update.toggled.connect(lambda v: self.cfg.update(cek_update=v))
        bu.addWidget(b_cek)
        bu.addStretch(1)
        bu.addWidget(self.cb_cek_update)
        sbl.addLayout(bu)
        akar_lay.addWidget(sb)

        # ---- Area Utama
        utama = QWidget()
        utama.setObjectName("transparan")
        ul = QVBoxLayout(utama)
        ul.setContentsMargins(0, 0, 0, 0)
        ul.setSpacing(0)

        kepala = self.kepala_utama = QWidget()
        kepala.setObjectName("transparan")
        kl = QVBoxLayout(kepala)
        kl.setContentsMargins(28, 22, 28, 8)
        kl.setSpacing(2)
        self.lbl_judul = QLabel("")
        self.lbl_judul.setObjectName("judul_besar")
        self.lbl_sub = QLabel("")
        self.lbl_sub.setObjectName("subjudul")
        self.lbl_sub.setWordWrap(True)
        kl.addWidget(self.lbl_judul)
        kl.addWidget(self.lbl_sub)
        ul.addWidget(kepala)

        self.stack = QStackedWidget()
        ul.addWidget(self.stack, 1)

        self.f_log = self._log()
        self.f_log.setVisible(False)
        log_wrap = QVBoxLayout()
        log_wrap.setContentsMargins(28, 4, 28, 16)
        log_wrap.addWidget(self.f_log)
        ul.addLayout(log_wrap)

        akar_lay.addWidget(utama, 1)

        # ---- Halaman
        self.hal = {}
        sc_dash = ui.ScrollHalaman()
        self._hal_dashboard(sc_dash.lay)
        self.hal["dash"] = sc_dash

        # Level 2 <-> Level 3 Laporan Pengawasan
        w_peng = QStackedWidget()
        w_peng.setObjectName("transparan")
        self.dash_pengawasan = ui.DashboardProyek(
            "Laporan Pengawasan",
            kartu_jenis=(),
            warna_aksen="AKSEN",
            teks_baru="+ Buat Proyek",
            pakai_progres=True,
            on_kembali=lambda: self.tampil("dash"),
            on_buka=self._buka_dari_list_pengawasan,
            on_baru=self._proyek_baru,
            on_rename=self._ganti_nama_dash_pengawasan,
            on_hapus=self._hapus_dash_pengawasan,
            on_duplikat=self._duplikat_pengawasan,
            teks_kosong="Belum ada proyek pengawasan. Klik '+ Buat Proyek' untuk memulai.",
        )
        w_peng.addWidget(self.dash_pengawasan)

        sc_peng = self._sc_peng = ui.ScrollHalaman()
        sc_peng.lay.addWidget(self._bar_proyek())
        self.nb = ui.NotebookSegmen()
        sc_peng.lay.addWidget(self.nb)
        t_buat, t_data = QWidget(), QWidget()
        t_buat.setObjectName("transparan")
        t_data.setObjectName("transparan")
        self.nb.add(t_buat, "Buat Laporan")
        self.nb.add(t_data, "Data & Pengaturan Proyek")
        self._hal_pengawasan_buat(t_buat)
        self._hal_pengawasan_data(t_data)
        w_peng.addWidget(sc_peng)
        self.hal["pengawasan"] = w_peng

        # Level 2 <-> Level 3 Laporan Fisik
        w_fis = QStackedWidget()
        w_fis.setObjectName("transparan")
        self.dash_fisik = ui.DashboardProyek(
            "Laporan Fisik",
            kartu_jenis=(),
            warna_aksen="SUKSES",
            teks_baru="+ Buat Proyek",
            pakai_progres=True,
            on_kembali=lambda: self.tampil("dash"),
            on_buka=self._buka_ruang_fisik,
            on_baru=self._proyek_fisik_baru,
            on_rename=self._ganti_nama_dash_fisik,
            on_hapus=self._hapus_dash_fisik,
            on_duplikat=self._duplikat_fisik,
            ekstra=[("Lanjut dari File Excel…", self._fisik_dari_excel)],
            teks_kosong="Belum ada proyek laporan fisik. Klik '+ Buat Proyek' untuk memulai.",
        )
        w_fis.addWidget(self.dash_fisik)

        sc_fis = ui.ScrollHalaman()
        self._hal_fisik(sc_fis.lay)
        w_fis.addWidget(sc_fis)
        self.hal["fisik"] = w_fis

        w_est = QWidget()
        w_est.setObjectName("transparan")
        w_est_l = QVBoxLayout(w_est)
        w_est_l.setContentsMargins(0, 0, 0, 0)
        self.hal["estimasi"] = w_est
        self._hal_estimasi_lay = w_est_l

        for k in ("dash", "pengawasan", "fisik", "estimasi"):
            self.stack.addWidget(self.hal[k])

        self._muat_awal()
        self._label_fisik()
        self.nb.select(1 if (self.paket and not self._kontrak_terisi()) else 0)
        self.tampil("dash")

    def _perbarui_kepala(self):
        nama = self.halaman
        di_dash_modul = (
            (nama in ("pengawasan", "fisik") and self.hal[nama].currentIndex() == 0)
            or (nama == "estimasi" and self.estimasi is not None and self.estimasi._hal_stack.currentIndex() == 0)
        )
        self.kepala_utama.setVisible(not di_dash_modul)

    def _perbarui_log_visibilitas(self):
        nama = self.halaman
        di_ruang = ((nama == "pengawasan" and self.hal["pengawasan"].currentIndex() == 1)
                    or (nama == "fisik" and self.hal["fisik"].currentIndex() == 1))
        self.f_log.setVisible(bool(di_ruang or self.proses))
        self._perbarui_kepala()

    def tampil(self, nama, ke_ruang=False):
        if nama not in self.hal:
            nama = "dash"
        if nama == "estimasi" and self.estimasi is None:
            try:
                import gui_estimasi
                self.estimasi = gui_estimasi.HalamanEstimasi(self, self.hal["estimasi"], DATA_APP)
                self._hal_estimasi_lay.addWidget(self.estimasi)
            except Exception as e:  # noqa: BLE001
                import traceback
                traceback.print_exc()
                ui.galat(self, "Estimasi RAB", f"Gagal membuka Estimasi RAB:\n{e}")
                nama = "dash"
        self.stack.setCurrentWidget(self.hal[nama])
        if nama in ("pengawasan", "fisik"):
            if ke_ruang:
                self.hal[nama].setCurrentIndex(1)
            else:
                self.hal[nama].setCurrentIndex(0)
            if self.hal[nama].currentIndex() == 0:
                if nama == "pengawasan":
                    self._segarkan_dash_pengawasan()
                else:
                    self._segarkan_dash_fisik()
            elif nama == "fisik":
                self._label_fisik()
                self.muat_data_fisik()
        elif nama == "estimasi" and self.estimasi is not None:
            if ke_ruang:
                self.estimasi.buka_ruang()
            else:
                self.estimasi.ke_dashboard()
        judul, sub = self.JUDUL[nama]
        self.lbl_judul.setText(judul)
        self.lbl_sub.setText(sub)
        for k, b in self.nav.items():
            b.setProperty("aktif", "true" if k == nama else "false")
            st = b.style()
            if st is not None:
                st.unpolish(b)
                st.polish(b)
        if nama == "dash":
            self._segarkan_dash()
        self.halaman = nama
        self.cfg["halaman_terakhir"] = nama
        self._perbarui_log_visibilitas()

    # ------------------------------------------------------------ Beranda
    def _hal_dashboard(self, lay):
        l_mod = QLabel("PILIH MODUL KERJA")
        l_mod.setObjectName("seksi")
        l_mod.setContentsMargins(6, 2, 6, 0)
        lay.addWidget(l_mod)

        grid = QGridLayout()
        grid.setSpacing(12)
        modul = (
            ("▤", "Laporan Pengawasan", "Buat laporan dari file laporan fisik kontraktor.",
             ("• Mingguan & Bulanan lanjut di 1 file Excel", "• Laporan Akhir & PPT (pekerjaan tunggal)",
              "• Pilihan file mentah Excel/Word & PDF"),
             "AKSEN_LEMBUT", "AKSEN", "pengawasan"),
            ("▦", "Laporan Fisik", "Olah RAB kontraktor menjadi paket laporan fisik.",
             ("• Proyek bertahap di 1 file Excel utama", "• MC-0, Kurva S, Mingguan, Bulanan & Harian",
              "• CCO Addendum, Realisasi & MC-100"),
             "SUKSES_LEMBUT", "SUKSES", "fisik"),
            ("∑", "Estimasi RAB", "Hitung estimasi biaya & pengendalian proyek.",
             ("• Database AHSP & harga per daerah", "• Rekap, RAP & analisis margin", "• Kebutuhan bahan, jadwal & progres"),
             "UNGU_LEMBUT", "UNGU", "estimasi"),
        )
        self._pil_mod, self._ket_mod = {}, {}
        for i, (ikon, judul, ket, poin, bg_i, fg_i, hal) in enumerate(modul):
            k = ui.KartuKlik()
            k.diklik.connect(lambda h=hal: self.tampil(h))
            kl = QVBoxLayout(k)
            kl.setContentsMargins(20, 20, 20, 20)
            kl.setSpacing(10)
            kep = QHBoxLayout()
            kep.addWidget(ui.LencanaIkon(ikon, bg_i, fg_i, 44))
            kep.addStretch(1)
            pil_jml = ui.Pil("0 proyek", bg_i, fg_i)
            kep.addWidget(pil_jml)
            kl.addLayout(kep)
            j = QLabel(judul)
            j.setStyleSheet("font-size: 17px; font-weight: 700;")
            kt = QLabel(ket)
            kt.setObjectName("sub")
            kt.setWordWrap(True)
            kl.addWidget(j)
            kl.addWidget(kt)
            kl.addWidget(ui.garis("h"))
            for p_ in poin:
                lp = QLabel(p_)
                lp.setStyleSheet("font-size: 12px;")
                kl.addWidget(lp)
            kl.addStretch(1)
            l_aktif = QLabel("")
            l_aktif.setObjectName("kecil")
            l_aktif.setWordWrap(True)
            kl.addWidget(l_aktif)
            kl.addWidget(ui.buat_tombol("Buka Proyek  ›", lambda _=False, h=hal: self.tampil(h), gaya="aksi"),
                         0, Qt.AlignmentFlag.AlignLeft)
            self._pil_mod[hal] = pil_jml
            self._ket_mod[hal] = l_aktif
            grid.addWidget(k, 0, i)
            grid.setColumnStretch(i, 1)
        lay.addLayout(grid)

        g_aktif = ui.Grup("Lanjutkan Cepat (Proyek Aktif Terakhir)")
        ba = QHBoxLayout()
        ba.setSpacing(12)
        for ikon, jdl, mod, fn, bg, fg in (
            ("▤", "Pengawasan", "pengawasan", lambda: self.tampil("pengawasan", ke_ruang=True), "AKSEN_LEMBUT", "AKSEN"),
            ("▦", "Laporan Fisik", "fisik", lambda: self.tampil("fisik", ke_ruang=True), "SUKSES_LEMBUT", "SUKSES"),
            ("∑", "Estimasi RAB", "estimasi", lambda: self.tampil("estimasi", ke_ruang=True), "UNGU_LEMBUT", "UNGU"),
        ):
            sel = ui.Kartu(lembut=True)
            sl = QHBoxLayout(sel)
            sl.setContentsMargins(14, 12, 14, 12)
            sl.setSpacing(10)
            sl.addWidget(ui.LencanaIkon(ikon, bg, fg, 34))
            inf = QVBoxLayout()
            inf.setSpacing(1)
            l1 = QLabel(jdl)
            l1.setObjectName("kecil")
            l2 = QLabel("—")
            l2.setStyleSheet("font-size: 13px; font-weight: 700;")
            inf.addWidget(l1)
            inf.addWidget(l2)
            sl.addLayout(inf, 1)
            sl.addWidget(ui.buat_tombol("Lanjut  ›", fn, gaya="lembut"))
            setattr(self, f"_lbl_cepat_{mod}", l2)
            ba.addWidget(sel, 1)
        g_aktif.lay_isi.addLayout(ba)
        lay.addWidget(g_aktif)

        cad = ui.Kartu()
        bc = QHBoxLayout(cad)
        bc.setContentsMargins(18, 12, 18, 12)
        bc.setSpacing(12)
        bc.addWidget(ui.LencanaIkon("⌗", "KARTU_2", "REDUP", 34))
        lc = QLabel("Rekap CAD — Rekap panjang, luas, dan jumlah objek per layer AutoCAD ke Excel")
        lc.setObjectName("sub")
        bc.addWidget(lc, 1)
        bc.addWidget(ui.Pil("Segera hadir"))
        lay.addWidget(cad)
        lay.addStretch(1)

    def _segarkan_dash(self):
        if not hasattr(self, "_pil_mod"):
            return
        dp = daftar_proyek()
        p_aktif = baca_proyek(self.cfg.get("proyek_aktif", ""))
        p_nm = p_aktif.get("nama") or (dp[0]["nama"] if dp else "Belum ada")
        self._pil_mod["pengawasan"].setText(f"{len(dp)} proyek")
        r = self.cfg.get("riwayat") or {}
        self._ket_mod["pengawasan"].setText(
            f"Aktif: {p_nm}" + (f" · {r['laporan']}" if r.get("laporan") else "")
        )
        self._lbl_cepat_pengawasan.setText(p_nm)

        df = self.gudang_fisik.daftar()
        f_nm = (self.fisik_data or {}).get("nama") or (df[0]["nama"] if df else "Belum ada")
        f_th = ringkas_tahap(deteksi_tahap_excel((self.fisik_data or {}).get("file_kerja", ""))["tahap"])
        self._pil_mod["fisik"].setText(f"{len(df)} proyek")
        self._ket_mod["fisik"].setText(f"Aktif: {f_nm} · {f_th}")
        self._lbl_cepat_fisik.setText(f_nm)

        from gui_estimasi import Gudang as GudangEstimasi
        de = GudangEstimasi(os.path.join(DATA_APP, "estimasi")).daftar()
        est_aktif = self.cfg.get("estimasi", {}).get("aktif")
        e_item = next((x for x in de if x["id"] == est_aktif), de[0] if de else None)
        e_nm = e_item["nama"] if e_item else "Belum ada"
        self._pil_mod["estimasi"].setText(f"{len(de)} proyek")
        self._ket_mod["estimasi"].setText(f"Aktif: {e_nm}" + (f" · {e_item['n_baris']} item" if e_item else ""))
        self._lbl_cepat_estimasi.setText(e_nm)

    # ------------------------------------------------------------ Laporan Fisik
    KARTU_FISIK = (
        ("mc0", "Buat MC-0", "RAB", "Pilih file → scan → sheet RAB → Database, RAB, MC-0", True),
        ("kurva", "Buat Kurva S", "MC-0", "Time schedule & kurva S rencana otomatis per tahap kerja", True),
        ("mingguan", "Laporan Mingguan", "Kurva S (TS)", "1 blok per minggu, rencana/realisasi/deviasi + sampul", True),
        ("bulanan", "Laporan Bulanan", "Lap. Mingguan", "Rekap tiap 4 minggu, 1 sheet per bulan + sampul", True),
        ("harian", "Laporan Harian", "Lap. Mingguan", "Volume dibagi ke hari kerja, tenaga AHSP, alat & bahan", True),
        ("mc100", "Buat MC-100", "MC-0 + Mingguan", "Realisasi s/d minggu terakhir + sampul MC-100", True),
        ("cco", "CCO / Addendum", "MC-0 (+ RAB Add)", "Sheet CCO: MC0 | CCO | tambah/kurang + TS Add", True),
        ("realpel", "Realisasi Pelaksanaan", "TS + Mingguan", "Kurva S rencana vs realisasi, deviasi & grafik + sampul", True),
    )
    IKON_FISIK = {"mc0": "Σ", "kurva": "∿", "mingguan": "▥", "bulanan": "▤",
                  "harian": "☰", "mc100": "✓", "cco": "⇄", "realpel": "↗"}
    WARNA_FISIK = {
        "mc0": ("AKSEN_LEMBUT", "AKSEN"), "kurva": ("UNGU_LEMBUT", "UNGU"),
        "mingguan": ("SUKSES_LEMBUT", "SUKSES"), "bulanan": ("TEAL_LEMBUT", "TEAL"),
        "harian": ("PERINGATAN_LEMBUT", "PERINGATAN"), "mc100": ("SUKSES_LEMBUT", "SUKSES"),
        "cco": ("PERINGATAN_LEMBUT", "PERINGATAN"), "realpel": ("AKSEN_LEMBUT", "AKSEN"),
    }

    def _bar_fisik(self):
        """Kartu kepala proyek: kembali ke daftar, nama proyek, status Excel & Simpan ke Excel (aksi paling sering).
        Semua urusan file Excel lain ada di tab 'Output Excel'."""
        k = ui.Kartu()
        b = QHBoxLayout(k)
        b.setContentsMargins(18, 12, 18, 12)
        b.setSpacing(12)
        b.addWidget(ui.buat_tombol("‹ Daftar Proyek", self._ke_dash_fisik))
        self.lbl_fisik_nama = QLabel("—")
        self.lbl_fisik_nama.setStyleSheet("font-size: 16px; font-weight: 700;")
        b.addWidget(self.lbl_fisik_nama, 1)
        self.lbl_fisik_info = QLabel("")  # dipakai _label_fisik; tidak ditampilkan
        self.lbl_fisik_info.setVisible(False)
        self.pil_fisik_kepala = ui.Pil("—")
        b.addWidget(self.pil_fisik_kepala)
        self.b_simpan_kepala = ui.buat_tombol("Simpan ke Excel", lambda: self.bar_data_fisik.simpan_excel(),
                                              gaya="aksi")
        b.addWidget(self.b_simpan_kepala)
        self.tombol_fisik.append(self.b_simpan_kepala)
        return k

    # tab bertingkat = alur kerja laporan fisik
    TAHAP_FISIK = (("1 · Data Proyek", (("Data Kontrak", "pn_kontrak"), ("RAB", "pn_rab"))),
                   ("2 · Perencanaan", (("MC-0", "pn_mc0"), ("Time Schedule", "pn_jadwal"))),
                   ("3 · Laporan Berkala", (("Mingguan", "pn_mingguan"), ("Harian", "pn_harian"),
                                            ("Bulanan", "pn_bulanan"), ("Realisasi Pelaksanaan", "pn_kurva"))),
                   ("4 · Addendum (CCO)", (("", "pn_cco"),)),
                   ("5 · Penutup (MC-100)", (("", "pn_mc100"),)),
                   ("6 · Output Excel", (("", "pn_output"),)))

    def ke_tab_fisik(self, tahap, sub=None):
        """Buka tab tahap ke-`tahap` (0-based) dan sub-tab `sub`."""
        self.nb_fisik.select(tahap)
        self.cfg["tab_fisik5"] = tahap
        nb_sub = self._nb_sub_fisik.get(tahap)
        if nb_sub is not None and sub is not None:
            nb_sub.select(sub)
            self.cfg[f"tab_fisik5_{tahap}"] = sub

    def _panel_fisik(self):
        return (self.pn_kontrak, self.pn_rab, self.pn_mc0, self.pn_jadwal, self.pn_mingguan, self.pn_harian,
                self.pn_bulanan, self.pn_kurva, self.pn_cco, self.pn_mc100, self.pn_output)

    def _hal_fisik(self, lay):
        lay.addWidget(self._bar_fisik())

        # data proyek (sumber utama) + tabel tiap laporan; Excel = output (tab 'Output Excel')
        self.kt_fisik = KonteksFisik()
        self._job_data_fisik = False
        self.pn_kontrak = PanelKontrak(self.kt_fisik)
        self.pn_rab = PanelRAB(self.kt_fisik)
        self.pn_mc0 = PanelMC0(self.kt_fisik)
        self.pn_jadwal = PanelJadwal(self.kt_fisik)
        self.pn_mingguan = PanelMingguan(self.kt_fisik)
        self.pn_harian = PanelHarian(self, self.kt_fisik)
        self.pn_bulanan = PanelBulanan(self.kt_fisik)
        self.pn_kurva = PanelKurva(self.kt_fisik)
        self.pn_cco = PanelCCO(self.kt_fisik)
        self.pn_mc100 = PanelMC100(self.kt_fisik)
        self.pn_output = PanelOutput(self, self.kt_fisik)
        self.bar_data_fisik = self.pn_output.bar
        self.bar_data_fisik.pil_ikut.append(self.pil_fisik_kepala)
        for pn in (self.pn_mingguan, self.pn_jadwal, self.pn_rab, self.pn_kontrak, self.pn_cco, self.pn_mc0,
                   self.pn_output, self.pn_harian):
            pn.berubah.connect(lambda p_=pn: self._data_fisik_berubah(p_))

        nb = self.nb_fisik = ui.NotebookSegmen()
        lay.addWidget(nb)
        self._nb_sub_fisik = {}
        for t, (judul, isi) in enumerate(self.TAHAP_FISIK):
            if len(isi) == 1:
                nb.add(getattr(self, isi[0][1]), judul)
                continue
            sub = ui.NotebookSegmen(padat=True)
            for lb, attr in isi:
                sub.add(getattr(self, attr), lb)
            sub.select(int(self.cfg.get(f"tab_fisik5_{t}", 0) or 0) if int(self.cfg.get(f"tab_fisik5_{t}", 0) or 0)
                       < len(isi) else 0)
            sub.berubah.connect(lambda i, tt=t: self.cfg.__setitem__(f"tab_fisik5_{tt}", i))
            self._nb_sub_fisik[t] = sub
            nb.add(sub, judul)
        nb.select(min(max(int(self.cfg.get("tab_fisik5", 2) or 0), 0), len(self.TAHAP_FISIK) - 1))
        nb.berubah.connect(lambda idx: self.cfg.__setitem__("tab_fisik5", idx))

        # menu lama (per laporan / laporan lengkap dari RAB) tidak ditampilkan lagi; widget tetap dibuat agar
        # tombol & fungsi lama yang dirujuk di tempat lain tetap ada
        t_lain = QWidget()
        t_lain.setObjectName("transparan")
        lain_lay = QVBoxLayout(t_lain)
        lain_lay.setContentsMargins(0, 0, 0, 0)
        t_lengkap, t_per = QWidget(), QWidget()
        lain_lay.addWidget(t_per)
        lain_lay.addWidget(t_lengkap)
        self._t_lain_fisik = t_lain
        t_lain.hide()

        # --- Tab 1: Laporan Lengkap
        ll_lay = QVBoxLayout(t_lengkap)
        ll_lay.setContentsMargins(0, 0, 0, 0)
        ll_lay.setSpacing(12)
        k = ui.Kartu()
        kl = QVBoxLayout(k)
        kl.setContentsMargins(24, 22, 24, 22)
        kl.setSpacing(12)

        atas = QHBoxLayout()
        atas.setSpacing(14)
        atas.addWidget(ui.LencanaIkon("★", "AKSEN_LEMBUT", "AKSEN", 48))
        j_box = QVBoxLayout()
        j_box.setSpacing(2)
        j = QLabel("Buat Laporan Lengkap Sekali Jalan")
        j.setStyleSheet("font-size: 19px; font-weight: 700;")
        s = QLabel("Dari 1 file RAB langsung menjadi 1 file laporan fisik lengkap. Centang laporan yang dibutuhkan, sisanya otomatis.")
        s.setObjectName("sub")
        s.setWordWrap(True)
        j_box.addWidget(j)
        j_box.addWidget(s)
        atas.addLayout(j_box, 1)
        kl.addLayout(atas)

        alur = QHBoxLayout()
        alur.setSpacing(6)
        for i, (key, t) in enumerate((("mc0", "MC-0"), ("kurva", "Kurva S"), ("mingguan", "Mingguan"),
                                      ("bulanan", "Bulanan"), ("harian", "Harian"), ("cco", "CCO"),
                                      ("realpel", "Realisasi"), ("mc100", "MC-100"))):
            if i:
                panah = QLabel("›")
                panah.setObjectName("sub")
                alur.addWidget(panah)
            alur.addWidget(ui.Pil(f"{self.IKON_FISIK.get(key, '')} {t}", "AKSEN_LEMBUT", "AKSEN"))
        alur.addStretch(1)
        kl.addLayout(alur)
        kl.addWidget(ui.garis("h"))

        for jdl, ket in (
            ("✓  Otomatis Saling Terhubung", "RAB → MC-0 → Kurva S → Mingguan → Bulanan saling terhubung formula; ubah sekali semua ikut."),
            ("✓  Sampul & Addendum Lengkap", "Sampul tiap laporan dibuat otomatis di sheet COVER; CCO langsung berlanjut ke TS Add & Mingguan Add."),
            ("✓  Aman Dilanjutkan Kapan Saja", "Bila satu tahap terhenti, hasil tahap sebelumnya tetap tersimpan dan bisa dilanjutkan di tab Per Laporan."),
        ):
            r = QHBoxLayout()
            l1 = QLabel(jdl)
            l1.setStyleSheet("font-weight: 600; font-size: 12px;")
            l1.setFixedWidth(230)
            l2 = QLabel(ket)
            l2.setObjectName("sub")
            l2.setWordWrap(True)
            r.addWidget(l1)
            r.addWidget(l2, 1)
            kl.addLayout(r)

        b_all = ui.buat_tombol("Mulai / Lanjutkan Laporan Lengkap  ›",
                               lambda: JendelaLengkap(self, self.cfg_fisik().get("laporan_lengkap", {}).get("output", "")
                                                      or self.cfg_fisik().get("lengkap", {}).get("output", ""),
                                                      mode="semua").exec(),
                               gaya="aksi")
        kl.addSpacing(4)
        kl.addWidget(b_all, 0, Qt.AlignmentFlag.AlignLeft)
        self.tombol_fisik.append(b_all)
        ll_lay.addWidget(k)
        cat = QLabel("Butuh satu laporan saja atau melanjutkan file yang sudah ada? Pilih segmen 'Per Laporan' di atas.")
        cat.setObjectName("kecil")
        ll_lay.addWidget(cat)
        ll_lay.addStretch(1)

        # --- Tab 2: Per Laporan
        pl_lay = QVBoxLayout(t_per)
        pl_lay.setContentsMargins(0, 0, 0, 0)
        pl_lay.setSpacing(12)

        k_al = ui.Kartu()
        al_l = QHBoxLayout(k_al)
        al_l.setContentsMargins(18, 12, 18, 12)
        al_l.setSpacing(8)
        lt = QLabel("ALUR BERANTAI")
        lt.setObjectName("seksi")
        al_l.addWidget(lt)
        for i, t in enumerate(("RAB", "MC-0", "Kurva S", "Mingguan", "Bulanan / Harian / MC-100")):
            if i:
                p_lbl = QLabel("›")
                p_lbl.setObjectName("sub")
                al_l.addWidget(p_lbl)
            al_l.addWidget(ui.Pil(t, "AKSEN_LEMBUT", "AKSEN"))
        al_l.addStretch(1)
        pl_lay.addWidget(k_al)

        grid = QGridLayout()
        grid.setSpacing(12)
        for i, (key, judul, masukan, ket, aktif) in enumerate(self.KARTU_FISIK):
            kf = ui.KartuKlik()
            kf.diklik.connect(lambda kk=key: self.buat_fisik(kk))
            kfl = QVBoxLayout(kf)
            kfl.setContentsMargins(18, 18, 18, 18)
            kfl.setSpacing(8)

            atas_f = QHBoxLayout()
            atas_f.setSpacing(10)
            bg_i, fg_i = self.WARNA_FISIK.get(key, ("AKSEN_LEMBUT", "AKSEN"))
            atas_f.addWidget(ui.LencanaIkon(self.IKON_FISIK.get(key, "•"), bg_i, fg_i, 36))
            jf = QLabel(judul)
            jf.setStyleSheet("font-size: 15px; font-weight: 700;")
            atas_f.addWidget(jf, 1)
            kfl.addLayout(atas_f)

            kfl.addWidget(ui.Pil(f"Butuh: {masukan}"))
            lk = QLabel(ket)
            lk.setObjectName("sub")
            lk.setWordWrap(True)
            kfl.addWidget(lk)
            kfl.addStretch(1)
            bf = ui.buat_tombol("Buat  ›", lambda _=False, kk=key: self.buat_fisik(kk), gaya="lembut")
            bf.setEnabled(aktif)
            kfl.addWidget(bf, 0, Qt.AlignmentFlag.AlignLeft)
            if aktif:
                self.tombol_fisik.append(bf)
            grid.addWidget(kf, i // 3, i % 3)
        for c in range(3):
            grid.setColumnStretch(c, 1)
        pl_lay.addLayout(grid)

    def buat_fisik(self, jenis):
        if jenis == "mc0":
            JendelaLengkap(self, self.cfg_fisik().get("lengkap", {}).get("output", ""), mode="mc0").exec()
        elif jenis == "kurva":
            JendelaKurvaS(self).exec()
        elif jenis == "cco":
            JendelaCCO(self).exec()
        elif jenis in ("harian", "mingguan", "bulanan", "mc100", "realpel"):
            JendelaMasukan(self, jenis).exec()

    # ------------------------------------------------------------ Laporan Pengawasan
    def _bar_proyek(self):
        k = ui.Kartu()
        b = QHBoxLayout(k)
        b.setContentsMargins(18, 12, 18, 12)
        b.setSpacing(10)
        b.addWidget(ui.buat_tombol("‹ Daftar Proyek", self._ke_dash_pengawasan))
        b.addWidget(ui.LencanaIkon("📁", "AKSEN_LEMBUT", "AKSEN", 34))
        self.lbl_proyek = QLabel("")
        self.lbl_proyek.setStyleSheet("font-size: 15px; font-weight: 700;")
        b.addWidget(self.lbl_proyek, 1)
        self._label_proyek()
        return k

    def _hal_pengawasan_buat(self, f):
        lay = QVBoxLayout(f)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(14)

        # Pekerjaan yang Belum Dikerjakan (Urutan Otomatis)
        self._pil_prog_peng = ui.Pil("Belum dihitung")
        g_buat = ui.Grup("Pekerjaan yang Belum Dikerjakan (Berurutan)", widget_kanan=self._pil_prog_peng)
        self.tombol = []
        self._antrean_info = None

        self._pil_q = {}
        self._ket_q = {}
        self._judul_q = {}
        daftar_tahap = (
            ("mingguan", "1. Laporan Mingguan  ›",
             "Klik judul untuk kerjakan · tambah / perbarui sheet M (n) ke file Excel proyek yang sama.",
             lambda: self.laporan("mingguan"), []),
            ("bulanan", "2. Laporan Bulanan (otomatis rekap mingguan)  ›",
             "Klik judul untuk kerjakan · rekap 4 minggu ke sheet B (n) di Excel yang sama (otomatis bila minggu lengkap).",
             lambda: self.laporan("bulanan"), []),
            ("akhir", "3. Laporan Akhir (otomatis setelah semua minggu selesai)  ›",
             "Klik judul untuk buat Laporan Akhir · rekap seluruh laporan (Cover, Akhir, Belakang).",
             lambda: self.laporan("akhir"),
             [("PDF Lengkap ›", lambda: self.laporan("lengkap"), "biasa")]),
            ("ppt", "4. Presentasi PPT (Mingguan & Bulanan)  ›",
             "Klik judul untuk buat semua PPT yang belum dibuat, atau pilih spesifik di kanan.",
             self._ppt_otomatis,
             [("PPT Mingguan ›", self.ppt_mingguan, "biasa"),
              ("PPT Bulanan ›", self.ppt_bulanan, "biasa")]),
        )
        for i, (key, jdl_txt, ket_txt, aksi_judul, btns) in enumerate(daftar_tahap):
            if i:
                g_buat.lay_isi.addWidget(ui.garis("h"))
            row_w = QWidget()
            row_w.setObjectName("transparan")
            rl = QHBoxLayout(row_w)
            rl.setContentsMargins(2, 4, 2, 4)
            rl.setSpacing(10)

            kiri = QVBoxLayout()
            kiri.setSpacing(2)
            bt_jdl = ui.buat_tombol(jdl_txt, aksi_judul, gaya="judul_klik")
            bt_jdl.setToolTip("Klik untuk menjalankan pekerjaan ini secara langsung")
            self._judul_q[key] = bt_jdl
            self.tombol.append(bt_jdl)
            kiri.addWidget(bt_jdl, 0, Qt.AlignmentFlag.AlignLeft)
            lk = QLabel(ket_txt)
            lk.setObjectName("kecil")
            lk.setWordWrap(True)
            self._ket_q[key] = lk
            kiri.addWidget(lk)
            rl.addLayout(kiri, 1)

            pil = ui.Pil("—")
            self._pil_q[key] = pil
            rl.addWidget(pil)
            for b_teks, b_fn, b_gaya in btns:
                bt = ui.buat_tombol(b_teks, b_fn, gaya=b_gaya)
                self.tombol.append(bt)
                rl.addWidget(bt)
            g_buat.lay_isi.addWidget(row_w)

        g_buat.lay_isi.addWidget(ui.garis("h"))
        bar_run = QHBoxLayout()
        bar_run.setSpacing(10)
        self.lbl_antrean = QLabel("Pilih file laporan fisik di tab 'Data & Pengaturan Proyek' untuk melihat pekerjaan yang belum dikerjakan.")
        self.lbl_antrean.setObjectName("sub")
        self.lbl_antrean.setWordWrap(True)
        bar_run.addWidget(self.lbl_antrean, 1)
        b_seg = ui.buat_tombol("Segarkan", self._muat_antrean_pengawasan)
        self.b_kerjakan_otomatis = ui.buat_tombol("▶  Kerjakan Berurutan Otomatis", self._kerjakan_berurutan, gaya="aksi")
        self.tombol.extend([b_seg, self.b_kerjakan_otomatis])
        bar_run.addWidget(b_seg)
        bar_run.addWidget(self.b_kerjakan_otomatis)
        g_buat.lay_isi.addLayout(bar_run)
        lay.addWidget(g_buat)
        lay.addStretch(1)

    def _hal_pengawasan_data(self, f):
        lay = QVBoxLayout(f)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(14)

        bar = ui.Kartu()
        bl_ = QHBoxLayout(bar)
        bl_.setContentsMargins(18, 12, 18, 12)
        bl_.setSpacing(8)
        lt = QLabel("File referensi, output, kontrak pengawasan, logo kop, ilustrasi paket, catatan & AI lokal.")
        lt.setObjectName("sub")
        bl_.addWidget(lt, 1)
        bl_.addWidget(ui.buat_tombol("Impor Kontrak…", self.impor_kontrak, gaya="lembut"))
        bl_.addWidget(ui.buat_tombol("Simpan Data", self.simpan_data, gaya="aksi"))
        lay.addWidget(bar)

        # 1. File Referensi (Laporan Fisik)
        hint_sumber = QLabel("Klik 2× baris untuk atur foto dokumentasi")
        hint_sumber.setObjectName("kecil")
        g_src = ui.Grup("File Referensi (Laporan Fisik)", widget_kanan=hint_sumber)

        tb = QHBoxLayout()
        tb.setSpacing(8)
        self._mode_val = "satu"
        self._seg_mode = ui.SegmenPilihan(["Satu Paket", "Gabungan"])
        self._seg_mode.berubah.connect(lambda idx, _: self._ganti_mode("satu" if idx == 0 else "banyak"))
        tb.addWidget(self._seg_mode)
        tb.addStretch(1)
        tb.addWidget(ui.buat_tombol("Atur Foto…", self._foto_paket_terpilih, gaya="lembut"))
        tb.addWidget(ui.buat_tombol("Ilustrasi…", self._ilustrasi_paket_terpilih))
        tb.addWidget(ui.buat_tombol("Segarkan", self._muat_paket))
        tb.addWidget(ui.buat_tombol("+ Tambah File", self._tambah_file, gaya="aksi"))
        g_src.lay_isi.addLayout(tb)

        self._kol_paket = [
            ("pilih", "Pilih", 48, "center"), ("paket", "Paket / Pekerjaan", 260, "w"),
            ("file", "File Excel", 210, "w"), ("minggu", "Realisasi", 92, "center"),
            ("ilustrasi", "Ilustrasi", 120, "center"), ("foto", "Foto Dokumentasi", 170, "w"),
        ]
        self.tv = QTableWidget()
        ui.atur_tabel(self.tv, self._kol_paket, stretch_kol=("paket", "file", "foto"), baris_tinggi=30)
        self.tv.setMinimumHeight(140)
        self.tv.setMaximumHeight(185)
        self.tv.cellClicked.connect(self._klik_paket)
        self.tv.cellDoubleClicked.connect(lambda *_: self._foto_paket_terpilih())
        g_src.lay_isi.addWidget(self.tv)

        kaki = QHBoxLayout()
        info_k = QVBoxLayout()
        info_k.setSpacing(2)
        self.lbl_paket = QLabel("")
        self.lbl_paket.setObjectName("sub")
        self.lbl_fisik = QLabel("")
        self.lbl_fisik.setObjectName("kecil")
        info_k.addWidget(self.lbl_paket)
        info_k.addWidget(self.lbl_fisik)
        kaki.addLayout(info_k, 1)
        kaki.addWidget(ui.buat_tombol("Hapus", self._hapus_file, gaya="bahaya"))
        g_src.lay_isi.addLayout(kaki)
        lay.addWidget(g_src)

        # 2. Output & Penyimpanan
        g_out = ui.Grup("Output & Penyimpanan",
                        catatan="Mingguan & Bulanan otomatis menyambung sheet di file Excel yang sama (kecuali mode PDF Saja). Kosongkan folder simpan untuk memakai folder 'LAPORAN PENGAWASAN' di sebelah file fisik.")
        r_fmt = QHBoxLayout()
        lf = QLabel("Format Dokumen")
        lf.setStyleSheet("font-weight: 600;")
        self._fmt_val = "excel_pdf"
        self._peta_fmt = ("excel", "excel_pdf", "pdf")
        self._seg_fmt = ui.SegmenPilihan(["Excel/Word", "Excel/Word + PDF", "PDF Saja"], aktif=1)
        self._seg_fmt.berubah.connect(self._ganti_format_dokumen)
        r_fmt.addWidget(lf)
        r_fmt.addStretch(1)
        r_fmt.addWidget(self._seg_fmt)
        g_out.lay_isi.addLayout(r_fmt)
        g_out.lay_isi.addWidget(ui.garis("h"))

        r_dir = QHBoxLayout()
        r_dir.setSpacing(8)
        ld = QLabel("Folder Simpan")
        ld.setStyleSheet("font-weight: 600;")
        ld.setFixedWidth(105)
        self.e_output = QLineEdit()
        self.b_buka_hasil2 = ui.buat_tombol("Hasil Terakhir", lambda: buka(self.file_terakhir), gaya="lembut")
        self.b_buka_hasil2.setEnabled(False)
        r_dir.addWidget(ld)
        r_dir.addWidget(self.e_output, 1)
        r_dir.addWidget(ui.buat_tombol("Pilih…", self._pilih_output))
        r_dir.addWidget(ui.buat_tombol("Buka Folder", lambda: buka(self.folder_output())))
        r_dir.addWidget(self.b_buka_hasil2)
        g_out.lay_isi.addLayout(r_dir)
        lay.addWidget(g_out)

        # 3. Data Kontrak (2 kolom rapi)
        g_kon = ui.Grup("Data Kontrak Konsultan Pengawas",
                        catatan="Impor hanya mengisi data pengawasan; data kontraktor diambil otomatis dari laporan fisik.")
        fk = QGridLayout()
        fk.setSpacing(10)
        self.ed_k = {}
        tengah = (len(FIELD_KONTRAK) + 1) // 2
        for idx, (lbl, key, ket) in enumerate(FIELD_KONTRAK):
            kol = 0 if idx < tengah else 1
            baris = idx if idx < tengah else idx - tengah
            sel = QVBoxLayout()
            sel.setSpacing(3)
            kep = QHBoxLayout()
            l1 = QLabel(lbl)
            l1.setStyleSheet("font-size: 12px; font-weight: 600;")
            kep.addWidget(l1)
            kep.addStretch(1)
            if ket:
                l2 = QLabel(ket)
                l2.setObjectName("kecil")
                kep.addWidget(l2)
            ed = QLineEdit()
            self.ed_k[key] = ed
            sel.addLayout(kep)
            sel.addWidget(ed)
            fk.addLayout(sel, baris, kol)
        fk.setColumnStretch(0, 1)
        fk.setColumnStretch(1, 1)
        g_kon.lay_isi.addLayout(fk)
        lay.addWidget(g_kon)

        # 2. Logo, Kop & Tanda Tangan
        g_logo = ui.Grup("Logo, Kop & Tanda Tangan",
                         catatan="File dipakai langsung dari lokasi aslinya (tidak disalin ke folder aplikasi).")
        self.ed_logo, self.lbl_thumb = {}, {}
        for i, (lbl, key, ket) in enumerate(LOGO):
            if i:
                g_logo.lay_isi.addWidget(ui.garis("h"))
            row = QHBoxLayout()
            row.setSpacing(12)
            th = QLabel()
            th.setFixedSize(120, 44)
            th.setAlignment(Qt.AlignmentFlag.AlignCenter)
            th.setStyleSheet("background-color: #FFFFFF; border: 1px solid #E5E5EA; border-radius: 8px; color: #6E6E73; font-size: 11px;")
            info = QVBoxLayout()
            info.setSpacing(1)
            l1 = QLabel(lbl)
            l1.setStyleSheet("font-weight: 600;")
            l2 = QLabel(ket)
            l2.setObjectName("kecil")
            info.addWidget(l1)
            info.addWidget(l2)
            ed = QLineEdit()
            ed.textChanged.connect(lambda _t, k=key: self._pratinjau(k))
            self.ed_logo[key], self.lbl_thumb[key] = ed, th
            row.addWidget(th)
            row.addLayout(info)
            row.addWidget(ed, 1)
            row.addWidget(ui.buat_tombol("Pilih…", lambda _=False, k=key: self.pilih_logo(k)))
            g_logo.lay_isi.addLayout(row)
        lay.addWidget(g_logo)

        # 5. Ilustrasi & Peta Lokasi Paket (1 baris 4 kolom)
        self._g_ilustrasi = g_gbr = ui.Grup("Ilustrasi & Peta Lokasi per Paket",
                                             catatan="Klik kotak untuk memilih atau mengganti gambar (.png / .jpg).")
        bi = QHBoxLayout()
        bi.addWidget(QLabel("Paket"))
        self.cb_paket_gbr = QComboBox()
        self.cb_paket_gbr.currentTextChanged.connect(lambda *_: self._tampil_ilustrasi())
        bi.addWidget(self.cb_paket_gbr, 1)
        g_gbr.lay_isi.addLayout(bi)
        self.grid_gbr = QGridLayout()
        self.grid_gbr.setSpacing(10)
        g_gbr.lay_isi.addLayout(self.grid_gbr)
        lay.addWidget(g_gbr)

        # 4. Catatan Pengawas & Kendala
        g_cat = ui.Grup("Catatan Pengawas & Kendala")
        l_cd = QLabel("Catatan default tiap minggu")
        l_cd.setStyleSheet("font-weight: 600; font-size: 12px;")
        self.e_catatan = QLineEdit()
        l_kd = QLabel("Daftar kendala (satu per baris)")
        l_kd.setStyleSheet("font-weight: 600; font-size: 12px;")
        self.t_kendala = QPlainTextEdit()
        self.t_kendala.setMaximumHeight(92)
        g_cat.lay_isi.addWidget(l_cd)
        g_cat.lay_isi.addWidget(self.e_catatan)
        g_cat.lay_isi.addWidget(l_kd)
        g_cat.lay_isi.addWidget(self.t_kendala)
        lay.addWidget(g_cat)

        # 5. AI Lokal (Narasi PPT Opsional)
        self.grup_ai = ui.GrupLipat("AI Lokal (Narasi PPT Opsional)", "Memeriksa Ollama…", terbuka=True)
        ba = QHBoxLayout()
        ba.setSpacing(8)
        ba.addWidget(QLabel("Model AI"))
        self.cb_model = QComboBox()
        self.cb_model.setEditable(True)
        self.cb_model.addItems([TANPA_AI] + MODEL_SARAN)
        self.cb_model.currentTextChanged.connect(lambda *_: self._status_ai(*getattr(self, "_ai_terakhir", (None, []))))
        ba.addWidget(self.cb_model, 1)
        ba.addWidget(ui.buat_tombol("Cek Status", self.cek_ollama))
        ba.addWidget(ui.buat_tombol("Unduh Model", self.unduh_model, gaya="lembut"))
        self.grup_ai.lay_isi.addLayout(ba)
        self.lbl_ai = QLabel("● memeriksa Ollama…")
        self.lbl_ai.setObjectName("kecil")
        self.grup_ai.lay_isi.addWidget(self.lbl_ai)
        lvram = QLabel("Rekomendasi VRAM 6 GB: qwen3:4b-instruct (±2 dtk/narasi).")
        lvram.setObjectName("kecil")
        self.grup_ai.lay_isi.addWidget(lvram)
        lay.addWidget(self.grup_ai)
        lay.addStretch(1)

    # ------------------------------------------------------------ Activity / Log Bar
    def _log(self):
        fl = ui.Kartu()
        self._log_terbuka = False
        fll = QVBoxLayout(fl)
        fll.setContentsMargins(16, 10, 16, 10)
        fll.setSpacing(8)

        bar = QHBoxLayout()
        bar.setSpacing(10)
        self.lbl_status_log = QLabel("●  Siap")
        self.lbl_status_log.setObjectName("sub")
        self.lbl_status_log.setStyleSheet("font-weight: 600;")
        self.pb = QProgressBar()
        self.pb.setFixedWidth(210)
        self.pb.setRange(0, 100)
        self.pb.setValue(0)
        self.pb.setTextVisible(False)
        self.b_stop = ui.buat_tombol("Hentikan", self.hentikan, gaya="bahaya")
        self.b_stop.setEnabled(False)
        self.b_buka_hasil = ui.buat_tombol("Buka Hasil", lambda: buka(self.file_terakhir), gaya="lembut")
        self.b_buka_hasil.setEnabled(False)
        self.b_bersih_log = ui.buat_tombol("Bersihkan", lambda: self.log.clear())
        self.b_bersih_log.setVisible(False)
        self.b_toggle_log = ui.buat_tombol("Log ▾", lambda: self._toggle_log())

        bar.addWidget(self.lbl_status_log)
        bar.addWidget(self.pb)
        bar.addStretch(1)
        bar.addWidget(self.b_stop)
        bar.addWidget(self.b_buka_hasil)
        bar.addWidget(self.b_bersih_log)
        bar.addWidget(self.b_toggle_log)
        fll.addLayout(bar)

        self.log = QPlainTextEdit()
        self.log.setObjectName("log_box")
        self.log.setReadOnly(True)
        self.log.setFixedHeight(130)
        self.log.setVisible(False)
        fll.addWidget(self.log)
        return fl

    def _toggle_log(self, paksa=None):
        buka_ = (not self._log_terbuka) if paksa is None else bool(paksa)
        self._log_terbuka = buka_
        self.b_toggle_log.setText("Log ▴" if buka_ else "Log ▾")
        self.b_bersih_log.setVisible(buka_)
        self.log.setVisible(buka_)

    # ------------------------------------------------------------ proyek
    @property
    def dir_proyek(self):
        return os.path.join(PROYEK_DIR, self.cfg.get("proyek_aktif", ""))

    def _siapkan_proyek(self):
        try:
            ada = daftar_proyek()
            pid = self.cfg.get("proyek_aktif")
            if not ada:
                pid = pindah_ke_proyek(self.cfg)
            elif pid not in {x["id"] for x in ada}:
                pid = ada[0]["id"]
            for k in KUNCI_PROYEK:
                self.cfg.pop(k, None)
            self.cfg["proyek_aktif"] = pid
            self.cfg.update({k: v for k, v in baca_proyek(pid).items() if k in KUNCI_PROYEK})
        except Exception as e:  # noqa: BLE001
            print("proyek:", e)

    def _excel_pengawasan_utama(self):
        out = self.folder_output()
        dipilih = [p for p in self.paket if p["dipilih"] and p["ada"]]
        calon = []
        if out and dipilih:
            multi = len(dipilih) > 1
            if multi:
                for p in dipilih:
                    if p.get("label"):
                        nm = f"Laporan Pengawasan {p['label']}.xlsx"
                        calon += [os.path.join(out, nm), os.path.join(out, p["label"], nm)]  # + letak lama
            else:
                nama = bl.nama_hasil("Laporan Pengawasan", out, "") + ".xlsx"
                calon += [os.path.join(out, nama), os.path.join(out, "LAPORAN MINGGUAN DAN BULANAN", nama)]
        ex_simpan = self.cfg.get("excel_hasil")
        if ex_simpan:
            calon.append(ex_simpan)
        return next((p for p in calon if p and os.path.isfile(p)), "")

    def _buka_excel_proyek(self):
        p = self._excel_pengawasan_utama()
        if p:
            buka(p)
        else:
            ui.info(self, "Excel Proyek", "Belum ada file Excel pengawasan. Buat Laporan Mingguan atau Bulanan dulu.")

    def _label_proyek(self):
        if not hasattr(self, "lbl_proyek"):
            return
        d = baca_proyek(self.cfg.get("proyek_aktif", ""))
        self.lbl_proyek.setText(d.get("nama") or "—")
        ex = self._excel_pengawasan_utama()
        if ex and not self.cfg.get("excel_hasil"):
            self.cfg["excel_hasil"] = ex
        self._segarkan_dash()

    def _simpan_proyek(self):
        pid = self.cfg.get("proyek_aktif")
        if not pid:
            return
        d = baca_proyek(pid)
        for k in KUNCI_PROYEK:
            d.pop(k, None)
        d.update({k: self.cfg[k] for k in KUNCI_PROYEK if k in self.cfg})
        d["diubah"] = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
        d.setdefault("nama", pid)
        tulis_proyek(pid, d)

    def _ganti_proyek(self, pid):
        if self.proses:
            ui.peringatan(self, "Proyek", "Proses masih berjalan. Tunggu selesai dulu.")
            return False
        if pid != self.cfg.get("proyek_aktif"):
            self._simpan()
            for k in KUNCI_PROYEK:
                self.cfg.pop(k, None)
            self.cfg["proyek_aktif"] = pid
            self.cfg.update({k: v for k, v in baca_proyek(pid).items() if k in KUNCI_PROYEK})
            self.cfg.setdefault("fisik_file", [])
        self._muat_awal()
        self._simpan()
        self._label_proyek()
        self.nb.select(1 if (self.paket and not self._kontrak_terisi()) else 0)
        self._tulis(f"Proyek dibuka: {baca_proyek(pid).get('nama', pid)}\n", "info")
        return True

    def _tanya_nama(self, judul, awal="", parent=None):
        val, ok = QInputDialog.getText(parent or self, judul, "Nama proyek (mis. nama paket / lokasi):", text=awal)
        return " ".join(val.split()) if ok else ""

    def _terapkan_setup(self, res):
        if not res:
            return
        pid = self.cfg.get("proyek_aktif")
        if res.get("nama") and pid:
            d = baca_proyek(pid)
            d["nama"] = res["nama"]
            tulis_proyek(pid, d)
        self.cfg["output"] = res.get("output", "")
        self.cfg["format"] = res.get("format", "excel_pdf")
        if res.get("model"):
            self.cfg["model"] = res["model"]
        self.cfg["mode_paket"] = res.get("mode_paket", "satu")
        self.cfg["fisik_file"] = res.get("fisik_file", [])
        self.cfg["kontrak"] = res.get("kontrak", {})
        self.cfg.pop("excel_hasil", None)
        self._muat_awal()
        self.simpan_data(diam=True)
        self._label_proyek()
        self._segarkan_dash_pengawasan()

    def _proyek_baru(self):
        sumber = dict(self.cfg) if self.cfg.get("kontrak") else None
        dlg = DialogSetupPengawasan(self, FIELD_KONTRAK, awal={}, salin_sumber=sumber, mode_baru=True, parent=self)
        if dlg.exec() != dlg.DialogCode.Accepted or not dlg.hasil:
            return None
        res = dlg.hasil
        isi = {
            "output": res["output"],
            "format": res["format"],
            "mode_paket": res["mode_paket"],
            "fisik_file": res["fisik_file"],
            "kontrak": res["kontrak"],
        }
        if res.get("salin"):
            self._simpan()
            for k in ("logo", "catatan", "kendala"):
                if k in self.cfg:
                    isi[k] = self.cfg[k]
        pid = proyek_baru(res["nama"], isi)
        if res.get("salin"):
            for nm in (bl.FORM_KONTRAK, "konfigurasi_laporan.json"):
                src = os.path.join(self.dir_proyek, nm)
                if os.path.isfile(src):
                    shutil.copyfile(src, os.path.join(PROYEK_DIR, pid, nm))
        if res.get("model"):
            self.cfg["model"] = res["model"]
        self._ganti_proyek(pid)
        if res.get("model"):
            self.cb_model.setCurrentText(res["model"])
        self.simpan_data(diam=True)
        self.nb.select(0)
        if hasattr(self, "hal") and "pengawasan" in self.hal:
            self._buka_ruang_pengawasan(pid)
        return pid

    def _buka_dari_list_pengawasan(self, pid):
        self._buka_ruang_pengawasan(pid)
        self.nb.select(0)

    def _ubah_setup_pengawasan(self):
        pid = self.cfg.get("proyek_aktif", "")
        d = baca_proyek(pid)
        awal = dict(d, **self.cfg)
        awal["nama"] = d.get("nama", pid)
        dlg = DialogSetupPengawasan(self, FIELD_KONTRAK, awal=awal, mode_baru=False, parent=self)
        if dlg.exec() == dlg.DialogCode.Accepted and dlg.hasil:
            self._terapkan_setup(dlg.hasil)

    def _ganti_nama_proyek(self, pid=None, parent=None):
        pid = pid or self.cfg.get("proyek_aktif")
        d = baca_proyek(pid)
        nama = self._tanya_nama("Ganti Nama Proyek", d.get("nama", ""), parent=parent)
        if not nama:
            return False
        if pid == self.cfg.get("proyek_aktif"):
            self._simpan()
            d = baca_proyek(pid)
        d["nama"] = nama
        tulis_proyek(pid, d)
        self._label_proyek()
        self._segarkan_dash_pengawasan()
        return True

    def _hapus_proyek(self, pid, parent=None):
        d = baca_proyek(pid)
        ada = daftar_proyek()
        if pid == self.cfg.get("proyek_aktif") and len(ada) <= 1:
            ui.peringatan(parent or self, "Hapus Proyek", "Minimal harus ada 1 proyek pengawasan tersimpan.")
            return False
        if not ui.tanya_ya_tidak(
                parent or self, "Hapus Proyek",
                f"Hapus proyek '{d.get('nama', pid)}'?\n\nFile laporan fisik, hasil laporan, logo & foto TIDAK dihapus.",
                peringatan_ikon=True):
            return False
        shutil.rmtree(os.path.join(PROYEK_DIR, pid), ignore_errors=True)
        if pid == self.cfg.get("proyek_aktif"):
            sisa = daftar_proyek()
            if sisa:
                self._ganti_proyek(sisa[0]["id"])
        return True

    def _segarkan_dash_pengawasan(self):
        if not hasattr(self, "dash_pengawasan"):
            return
        rows = []
        for x in daftar_proyek():
            d = baca_proyek(x["id"])
            lok = (d.get("kontrak") or {}).get("lokasi") or ""
            ex = x.get("excel_hasil") or ""
            inf = bl.daftar_sheet_excel(ex) if ex and os.path.isfile(ex) else {"minggu": [], "bulan": []}
            hilang = any(f.get("path") and not os.path.exists(f["path"]) for f in (d.get("fisik_file") or []))
            n_mg = len(inf["minggu"])
            if hilang:
                st = ("Perlu perhatian", "BAHAYA_LEMBUT", "BAHAYA")
                wr_p = "BAHAYA"
                pct = max(15, min(90, round(n_mg / 14 * 100))) if n_mg else 15
            elif "akhir" in (x.get("terakhir") or "").lower() or "lengkap" in (x.get("terakhir") or "").lower():
                st = ("Baik", "SUKSES_LEMBUT", "SUKSES")
                wr_p = "SUKSES"
                pct = 100
            elif n_mg or inf["bulan"] or x.get("n_file"):
                st = ("Berjalan", "AKSEN_LEMBUT", "AKSEN")
                wr_p = "AKSEN"
                pct = min(95, max(12 if x.get("n_file") else 0, round(n_mg / 14 * 100)))
            else:
                st = ("Baru", "KARTU_2", "REDUP")
                wr_p = "AKSEN"
                pct = 0
            bag = [b for b in (
                lok,
                f"{x['n_file']} file fisik",
                (f"Sheet: {x['excel_teks']}" if x["excel_teks"] != "Belum ada" else ""),
                x["terakhir"] or "Belum ada laporan",
            ) if b]
            rows.append({
                "id": x["id"],
                "nama": x["nama"],
                "ket": " · ".join(bag),
                "status": st,
                "progres": pct,
                "warna_progres": wr_p,
            })
        self.dash_pengawasan.muat(rows, self.cfg.get("proyek_aktif"))

    def _ke_dash_pengawasan(self):
        self._simpan()
        self._segarkan_dash_pengawasan()
        self.hal["pengawasan"].setCurrentIndex(0)
        self._perbarui_log_visibilitas()

    def _buka_ruang_pengawasan(self, pid=None):
        if pid and not self._ganti_proyek(pid):
            return
        self.hal["pengawasan"].setCurrentIndex(1)
        self._perbarui_log_visibilitas()

    def _ganti_nama_dash_pengawasan(self, pid):
        self._ganti_nama_proyek(pid, parent=self)

    def _hapus_dash_pengawasan(self, pid):
        if self._hapus_proyek(pid, parent=self):
            self._segarkan_dash_pengawasan()

    def _duplikat_pengawasan(self, pid):
        d = baca_proyek(pid)
        nama = self._tanya_nama("Duplikat Proyek Pengawasan", (d.get("nama") or "") + " (salinan)")
        if not nama:
            return
        isi = {k: d[k] for k in KUNCI_PROYEK if k in d and k not in ("riwayat", "excel_hasil")}
        baru = proyek_baru(nama, isi)
        for nm in (bl.FORM_KONTRAK, "konfigurasi_laporan.json"):
            src = os.path.join(PROYEK_DIR, pid, nm)
            if os.path.isfile(src):
                shutil.copyfile(src, os.path.join(PROYEK_DIR, baru, nm))
        self._segarkan_dash_pengawasan()

    def _dialog_proyek(self):
        self._ke_dash_pengawasan()

    # ------------------------------------------------------------ proyek Laporan Fisik
    def cfg_fisik(self):
        return self.fisik_data

    def simpan_fisik(self):
        if getattr(self, "fisik_pid", None) and self.fisik_data is not None:
            self.gudang_fisik.tulis(self.fisik_pid, self.fisik_data)
            self._label_fisik()
            self._segarkan_dash_fisik()
            self._segarkan_dash()

    def _siapkan_proyek_fisik(self):
        try:
            pid = self.cfg.get("proyek_fisik_aktif")
            ada = {x["id"] for x in self.gudang_fisik.daftar()}
            if not ada:
                pid = self.gudang_fisik.migrasi_dari_cfg(self.cfg)
            elif pid not in ada:
                pid = next(iter(ada))
            for k in KUNCI_FISIK:
                self.cfg.pop(k, None)
            self.cfg["proyek_fisik_aktif"] = pid
            self.fisik_pid = pid
            self.fisik_data = self.gudang_fisik.baca(pid) or {"nama": "Proyek Fisik 1"}
        except Exception as e:  # noqa: BLE001
            print("proyek fisik:", e)

    def folder_data_fisik(self):
        return os.path.join(self.gudang_fisik.dir_proyek, self.fisik_pid) if self.fisik_pid else ""

    def muat_data_fisik(self):
        """Muat data_laporan.json proyek fisik aktif ke panel (bar status, Mingguan, Kurva S)."""
        if not hasattr(self, "kt_fisik"):
            return
        try:
            self.kt_fisik.muat(self.folder_data_fisik())
        except Exception as e:  # noqa: BLE001
            self.kt_fisik.data = None
            ui.galat(self, "Data proyek", f"Data proyek tidak terbaca:\n{e}")
        self.bar_data_fisik.segarkan()
        for pn in self._panel_fisik():
            pn.muat()

    def _data_fisik_berubah(self, sumber=None):
        """Satu panel mengubah data proyek: panel lain & bar status ikut disegarkan (panel sumber sudah)."""
        self.bar_data_fisik.segarkan()
        for pn in self._panel_fisik():
            if pn is not sumber:
                pn.muat()

    def impor_data_fisik(self, path):
        """Ambil data dari file Excel laporan fisik ke data proyek aktif (proses latar)."""
        if not (path and os.path.exists(path) and self.fisik_pid):
            return
        self.pn_mingguan.simpan_sekarang()
        self._job_data_fisik = True
        self.jalankan([os.path.join(HERE, "data_fisik.py"), "impor", path, "--proyek", self.folder_data_fisik()],
                      "Ambil data dari Excel", hasil=None)

    def _folder_fisik_aktif(self):
        d = self.cfg_fisik()
        fk = d.get("file_kerja") or ""
        if fk and os.path.exists(os.path.dirname(fk)):
            return os.path.dirname(fk)
        out = d.get("laporan_lengkap", {}).get("output") or d.get("lengkap", {}).get("output") or ""
        return out if out and os.path.isdir(out) else ""

    def _label_fisik(self):
        if not hasattr(self, "lbl_fisik_nama"):
            return
        d = self.cfg_fisik()
        fk = d.get("file_kerja") or ""
        det = deteksi_tahap_excel(fk)
        tset = set(det["tahap"])
        self.lbl_fisik_nama.setText(d.get("nama") or "—")
        r = d.get("riwayat") or {}
        ket_f = os.path.basename(fk) if det["ada"] else ("File tidak ditemukan" if fk else "Belum ada file Excel proyek")
        ket_r = f"  ·  Terakhir: {r['laporan']} ({r.get('waktu', '')})" if r.get("laporan") else ""
        self.lbl_fisik_info.setText(f"File: {ket_f}  ·  Tahap: {ringkas_tahap(det['tahap'])}{ket_r}")
        if hasattr(self, "b_buka_fisik"):
            self.b_buka_fisik.setEnabled(det["ada"])
        for k_, pil in getattr(self, "_pil_tahap", {}).items():
            if k_ in tset:
                pil.atur(f"✓ {dict(URUTAN_TAHAP)[k_]}", "SUKSES_LEMBUT", "SUKSES")
            else:
                pil.atur(dict(URUTAN_TAHAP)[k_], "KARTU_2", "REDUP")

    def _pilih_file_fisik(self):
        awal = self._folder_fisik_aktif() or os.path.expanduser("~")
        p, _ = QFileDialog.getOpenFileName(
            self, "Pilih file Excel laporan fisik untuk dilanjutkan", awal, "Excel (*.xlsx *.xlsm)")
        if not p:
            return
        self.fisik_data["file_kerja"] = os.path.normpath(p)
        self.simpan_fisik()
        d = self.kt_fisik.data
        if d is None or ui.tanya_ya_tidak(
                self, "Ambil Data", "Ambil data laporan dari file ini ke aplikasi (menimpa data proyek yang ada; "
                                    "data lama tetap dicadangkan)?"):
            self.impor_data_fisik(os.path.normpath(p))

    def _buka_folder_fisik(self):
        out = ((getattr(self, "kt_fisik", None) and self.kt_fisik.data) or {}).get("output") or ""
        d = os.path.dirname(out) if out and os.path.isdir(os.path.dirname(out)) else self._folder_fisik_aktif()
        if d:
            buka(d)

    def _buka_file_fisik(self):
        out = ((getattr(self, "kt_fisik", None) and self.kt_fisik.data) or {}).get("output") or ""
        p = out if out and os.path.exists(out) else (self.cfg_fisik().get("file_kerja") or "")
        if p and os.path.exists(p):
            buka(p)
        else:
            ui.info(self, "Buka File Excel", "File Excel proyek belum ada. Buat dengan 'Bangun Ulang Excel…'.")

    def _segarkan_dash_fisik(self):
        if not hasattr(self, "dash_fisik"):
            return
        rows = []
        for x in self.gudang_fisik.daftar():
            d = self.gudang_fisik.baca(x["id"]) or {}
            lok = ((d.get("lengkap") or {}).get("data") or {}).get("lokasi") or ""
            th = x["tahap"]
            n_th = len(th)
            if x["file_kerja"] and not x["file_ada"]:
                st = ("Perlu perhatian", "BAHAYA_LEMBUT", "BAHAYA")
                wr_p = "BAHAYA"
                pct = max(15, round(n_th / len(URUTAN_TAHAP) * 100))
            elif "mc100" in th:
                st = ("Baik", "SUKSES_LEMBUT", "SUKSES")
                wr_p = "SUKSES"
                pct = 100
            elif n_th:
                st = ("Berjalan", "PERINGATAN_LEMBUT", "PERINGATAN")
                wr_p = "SUKSES"
                pct = min(95, round(n_th / len(URUTAN_TAHAP) * 100))
            else:
                st = ("Baru", "KARTU_2", "REDUP")
                wr_p = "SUKSES"
                pct = 0
            fk = x["file_nama"] or "Belum ada file Excel"
            if x["file_kerja"] and not x["file_ada"]:
                fk += " (hilang)"
            bag = [b for b in (lok, fk, f"Tahap: {x['tahap_teks']}") if b]
            rows.append({
                "id": x["id"],
                "nama": x["nama"],
                "ket": " · ".join(bag),
                "status": st,
                "progres": pct,
                "warna_progres": wr_p,
            })
        self.dash_fisik.muat(rows, self.fisik_pid)

    def _ke_dash_fisik(self):
        if hasattr(self, "pn_mingguan"):
            self.pn_mingguan.simpan_sekarang()
        self.simpan_fisik()
        self._segarkan_dash_fisik()
        self.hal["fisik"].setCurrentIndex(0)
        self._perbarui_log_visibilitas()

    def _buka_ruang_fisik(self, pid=None):
        if hasattr(self, "pn_mingguan"):
            self.pn_mingguan.simpan_sekarang()
        if pid and pid != self.fisik_pid:
            d = self.gudang_fisik.baca(pid)
            if d is None:
                return
            self.fisik_pid, self.fisik_data = pid, d
            self.cfg["proyek_fisik_aktif"] = pid
        self._label_fisik()
        self.muat_data_fisik()
        self.hal["fisik"].setCurrentIndex(1)
        self._perbarui_log_visibilitas()

    def _proyek_fisik_baru(self):
        """Proyek baru: wizard (scan RAB -> data kontrak -> output) langsung jadi data proyek; atau proyek kosong."""
        if hasattr(self, "pn_mingguan"):
            self.pn_mingguan.simpan_sekarang()
        k_aktif = (self.kt_fisik.data or {}).get("kontrak") if hasattr(self, "kt_fisik") else None
        from PySide6.QtWidgets import QDialog
        wz = WizardProyekFisik(self, kontrak_awal=k_aktif)
        if wz.exec() != QDialog.DialogCode.Accepted or not wz.hasil:
            return
        h = wz.hasil
        if not wz.kosong:
            import data_fisik as dfm
            pid = self.gudang_fisik.baru(h["nama"], {"file_kerja": h["output"]})
            folder = os.path.join(self.gudang_fisik.dir_proyek, pid)
            try:
                data = dfm.proyek_dari_rab(h["rab"], h["kontrak"], folder, h["output"], h["langkah"])
                dfm.simpan(folder, data)
            except Exception as e:  # noqa: BLE001
                ui.galat(self, "Proyek Baru", f"Gagal menyusun data proyek:\n{e}")
                return
            self._buka_ruang_fisik(pid)
            self.ke_tab_fisik(1, 1)  # Perencanaan > Time Schedule: periksa jadwal hasil susun otomatis
            if h.get("bangun"):
                self.bar_data_fisik._jalankan(["bangun", "--output", h["output"]], "Buat Excel laporan fisik",
                                              h["output"])
            return
        nama = h["nama"]
        isi = {}
        if self.fisik_data and ui.tanya_ya_tidak(
                self, "Proyek Baru",
                "Salin data kontrak, nama OPD & kop dari proyek fisik yang sedang dibuka?"):
            leng = self.fisik_data.get("lengkap") or {}
            isi["lengkap"] = {
                "data": dict(leng.get("data") or {}),
                "kop_dinas": leng.get("kop_dinas", ""),
                "kop_kontraktor": leng.get("kop_kontraktor", ""),
                "kop_pengawas": leng.get("kop_pengawas", ""),
                "kuning": leng.get("kuning", True),
            }
        pid = self.gudang_fisik.baru(nama, isi)
        self._buka_ruang_fisik(pid)

    def _fisik_dari_excel(self):
        p, _ = QFileDialog.getOpenFileName(
            self, "Pilih file Excel MC-0 / Laporan Fisik yang ingin dilanjutkan", "", "Excel (*.xlsx *.xlsm)")
        if not p:
            return
        p = os.path.normpath(p)
        nama_def = os.path.splitext(os.path.basename(p))[0][:60]
        nama = self._tanya_nama("Proyek dari File Excel", nama_def)
        if not nama:
            return
        pid = self.gudang_fisik.baru(nama, {"file_kerja": p})
        self._buka_ruang_fisik(pid)
        self.impor_data_fisik(p)

    def _ganti_nama_dash_fisik(self, pid):
        d = self.gudang_fisik.baca(pid) or {}
        nama = self._tanya_nama("Ganti Nama Proyek Fisik", d.get("nama", ""), parent=self)
        if not nama:
            return
        self.gudang_fisik.ganti_nama(pid, nama)
        if pid == self.fisik_pid:
            self.fisik_data["nama"] = nama
            self._label_fisik()
        self._segarkan_dash_fisik()

    def _duplikat_fisik(self, pid):
        d = self.gudang_fisik.baca(pid) or {}
        nama = self._tanya_nama("Duplikat Proyek Fisik", (d.get("nama") or "") + " (salinan)")
        if nama:
            self.gudang_fisik.duplikat(pid, nama)
            self._segarkan_dash_fisik()

    def _hapus_dash_fisik(self, pid):
        ada = self.gudang_fisik.daftar()
        if pid == self.fisik_pid and len(ada) <= 1:
            ui.peringatan(self, "Hapus Proyek", "Minimal harus ada 1 proyek laporan fisik tersimpan.")
            return
        d = self.gudang_fisik.baca(pid) or {}
        if not ui.tanya_ya_tidak(
                self, "Hapus Proyek",
                f"Hapus proyek '{d.get('nama', pid)}'?\n\nFile Excel RAB / Laporan Fisik TIDAK dihapus.",
                peringatan_ikon=True):
            return
        self.gudang_fisik.hapus(pid)
        if pid == self.fisik_pid:
            sisa = self.gudang_fisik.daftar()
            if sisa:
                self._buka_ruang_fisik(sisa[0]["id"])
        self._segarkan_dash_fisik()

    # ------------------------------------------------------------ pembaruan
    def cek_update(self, diam=True):
        import pembaru
        if diam and (not self.cfg.get("cek_update", True) or not FROZEN):
            return

        def kerja():
            try:
                self._sig_update.emit("ok", pembaru.cek(), diam)
            except Exception as e:  # noqa: BLE001
                self._sig_update.emit("galat", str(e), diam)

        threading.Thread(target=kerja, daemon=True).start()

    def _hasil_cek_update(self, jenis, isi, diam):
        if jenis == "galat":
            if not diam:
                ui.peringatan(self, "Cek Update", f"Tidak bisa cek pembaruan:\n{isi}")
            return
        self.info_update = isi
        if isi:
            self.b_update.setText(f"⬆  Update tersedia (build {isi['build']})")
            self.b_update.setVisible(True)
            if not diam:
                self.perbarui()
        else:
            self.b_update.setVisible(False)
            if not diam:
                ui.info(self, "Cek Update", "Aplikasi sudah versi terbaru.")

    def perbarui(self):
        import pembaru
        info = self.info_update
        if not info:
            return
        if self.proses:
            ui.info(self, "Update", "Tunggu proses yang sedang berjalan selesai dulu.")
            return
        sendiri = pembaru.build_sendiri()
        teks = (f"Versi sekarang: {sendiri['versi']} (build {sendiri['build']})\n"
                f"Versi baru: {info.get('versi')} (build {info['build']}, {info.get('waktu', '')})\n\n"
                + (f"Perubahan terakhir:\n{info['catatan']}\n\n" if info.get("catatan") else ""))
        if not pembaru.bisa_dipasang():
            ui.info(self, "Update", teks + "Dijalankan dari kode sumber: perbarui lewat git pull.")
            return
        if not ui.tanya_ya_tidak(self, "Update", teks + "Unduh dan pasang sekarang? Aplikasi akan dibuka ulang."):
            return
        JendelaUpdate(self, info).exec()

    # ------------------------------------------------------------ muat & simpan data proyek
    def _gambar_paket(self, path):
        return self.cfg.setdefault("gambar", {}).setdefault(path, {"ilustrasi": {}, "foto": {}})

    def _rujukan(self):
        bl.pasang_rujukan(self.dir_proyek, {
            "logo": {k: ed.text().strip() for k, ed in self.ed_logo.items()} if hasattr(self, "ed_logo")
            else self.cfg.get("logo"),
            "gambar": self.cfg.get("gambar"),
        })

    def _catat_riwayat(self, teks):
        self.cfg["riwayat"] = {"laporan": teks, "waktu": dt.datetime.now().strftime("%d/%m/%Y %H:%M")}
        self._simpan()
        self._label_proyek()

    def _muat_awal(self):
        c = self.cfg
        k = c.get("kontrak") or self._baca_form(os.path.join(SKILL_DIR, bl.FORM_KONTRAK))
        for key, ed in self.ed_k.items():
            ed.setText(str(k.get(key, "") or ""))
        logo = c.get("logo") or {}
        for _, key, _ in LOGO:
            p = logo.get(key) or bl.cari_gambar(os.path.join(SKILL_DIR, "src"), key) or ""
            self.ed_logo[key].setText(p)
        konf = _baca_json(os.path.join(SKILL_DIR, "konfigurasi_laporan.json"), {})
        self.e_catatan.setText(c.get("catatan", (konf.get("catatan_mingguan") or {}).get("default", "")))
        self.t_kendala.setPlainText("\n".join(c.get("kendala", konf.get("kendala") or [])))
        self._fisik_awal = c.get("fisik") or (FISIK_DEFAULT if os.path.isdir(FISIK_DEFAULT) else "")
        if "fisik_file" not in c and self._fisik_awal:
            try:
                proyek, base = bl.lokasi_data(self._fisik_awal)
                c["fisik_file"] = [{"path": x["data"], "dipilih": True}
                                   for x in bl.cari_paket(proyek, "LAPORAN FISIK.xlsx", None, base)
                                   if os.path.exists(x["data"]) and bl.adalah_laporan_fisik(x["data"])]
            except Exception:  # noqa: BLE001
                c["fisik_file"] = []
        self.e_output.setText(c.get("output", ""))
        self.cb_model.setCurrentText(c.get("model", MODEL_SARAN[0]))
        fmt = c.get("format") or ("excel" if c.get("tanpa_pdf") else "excel_pdf")
        self._fmt_val = fmt if fmt in self._peta_fmt else "excel_pdf"
        self._seg_fmt.set_index(self._peta_fmt.index(self._fmt_val))
        mode = c.get("mode_paket") or ("banyak" if sum(x.get("dipilih", True) for x in c.get("fisik_file", [])) > 1 else "satu")
        self._mode_val = mode
        self._seg_mode.set_index(0 if mode == "satu" else 1)
        self._muat_paket()

    def _baca_form(self, path):
        if not path or not os.path.exists(path):
            return {}
        isian = bl.baca_kontrak_dokumen(path) if path.lower().endswith((".docx", ".xlsx", ".xlsm")) else \
            bl.baca_form_kontrak(path)
        label_ke_key = {lbl.upper(): key for lbl, key, _ in FIELD_KONTRAK}
        label_ke_key["NILAI SPK"] = "nilai_spk"
        return {label_ke_key[lab]: v for lab, v in isian.items() if lab in label_ke_key}

    def _kontrak_terisi(self):
        return bool(self.ed_k["pekerjaan"].text().strip() and self.ed_k["konsultan"].text().strip())

    def impor_kontrak(self):
        p, _ = QFileDialog.getOpenFileName(
            self, "Pilih dokumen data kontrak (Word / Excel / teks)", "",
            "Data kontrak (*.docx *.xlsx *.xlsm *.txt);;Word (*.docx);;Excel (*.xlsx *.xlsm);;Teks (*.txt)",
        )
        if not p:
            return
        k = self._baca_form(p)
        if not k:
            ui.peringatan(self, "Impor", "Tidak ada isian kontrak yang dikenali di file itu.")
            return
        for key, ed in self.ed_k.items():
            if key in k:
                ed.setText(k[key])
        self._tulis(f"Data kontrak diimpor dari {p} ({len(k)} isian). Periksa lalu klik Simpan.\n", "info")

    def pilih_logo(self, key):
        awal = os.path.dirname(self.ed_logo[key].text()) or os.path.expanduser("~")
        p, _ = QFileDialog.getOpenFileName(
            self, f"Pilih gambar {key}", awal if os.path.isdir(awal) else "",
            "Gambar (*.png *.jpg *.jpeg *.bmp *.gif);;Semua (*.*)",
        )
        if p:
            self.ed_logo[key].setText(os.path.normpath(p))

    def _pratinjau(self, key):
        lbl, p = self.lbl_thumb[key], self.ed_logo[key].text().strip()
        if not p or not os.path.exists(p):
            lbl.setPixmap(QPixmap())
            lbl.setText("belum dipilih" if not p else "tidak ada")
            return
        pm = QPixmap(p)
        if pm.isNull():
            lbl.setPixmap(QPixmap())
            lbl.setText("bukan gambar")
            return
        lbl.setText("")
        lbl.setPixmap(pm.scaled(114, 38, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation))

    # ------------------------------------------------------------ ilustrasi paket
    def _paket_gbr(self):
        nama = self.cb_paket_gbr.currentText()
        for p in self.paket:
            if p["ada"] and self._nama_paket_gbr(p) == nama:
                return p
        return None

    def _nama_paket_gbr(self, p):
        return f"{p['label'] or os.path.splitext(os.path.basename(p['path']))[0]}  —  {os.path.basename(p['path'])}"

    def _isi_paket_gbr(self):
        if not hasattr(self, "cb_paket_gbr"):
            return
        nama = [self._nama_paket_gbr(p) for p in self.paket if p["ada"]]
        lama = self.cb_paket_gbr.currentText()
        self.cb_paket_gbr.blockSignals(True)
        self.cb_paket_gbr.clear()
        self.cb_paket_gbr.addItems(nama)
        if lama in nama:
            self.cb_paket_gbr.setCurrentText(lama)
        else:
            pilih = [self._nama_paket_gbr(p) for p in self.paket if p["ada"] and p["dipilih"]]
            if pilih or nama:
                self.cb_paket_gbr.setCurrentText((pilih or nama)[0])
        self.cb_paket_gbr.blockSignals(False)
        self._tampil_ilustrasi()

    def _tampil_ilustrasi(self):
        while self.grid_gbr.count():
            it = self.grid_gbr.takeAt(0)
            if it.widget():
                it.widget().deleteLater()
        p = self._paket_gbr()
        if not p:
            lbl = QLabel("Tambah file laporan fisik di bagian 'File Referensi (Laporan Fisik)' di atas terlebih dulu.")
            lbl.setObjectName("kecil")
            self.grid_gbr.addWidget(lbl, 0, 0)
            return
        folders = [f_ for f_ in bl.paket_dari_file([p["path"]], data_app=self.dir_proyek)[0]["src"] if f_]
        for i, (key, judul) in enumerate(GAMBAR_PAKET):
            sel = ui.Kartu(lembut=True)
            sl = QVBoxLayout(sel)
            sl.setContentsMargins(10, 10, 10, 8)
            sl.setSpacing(6)
            g = bl.cari_gambar_di(folders, key)
            prev = QLabel()
            prev.setAlignment(Qt.AlignmentFlag.AlignCenter)
            prev.setFixedHeight(88)
            prev.setCursor(Qt.CursorShape.PointingHandCursor)
            prev.setStyleSheet(
                f"background-color: {ui.warna('KARTU')}; border: 1px dashed {ui.warna('GARIS')}; "
                f"border-radius: 8px; color: {ui.warna('REDUP')}; font-size: 11px;"
            )
            ok_img = False
            if g and os.path.exists(g):
                pm = QPixmap(g)
                if not pm.isNull():
                    prev.setPixmap(pm.scaled(140, 84, Qt.AspectRatioMode.KeepAspectRatio,
                                             Qt.TransformationMode.SmoothTransformation))
                    prev.setStyleSheet("background-color: #FFFFFF; border-radius: 8px;")
                    ok_img = True
            if not ok_img:
                prev.setText(("✔ ada\n" if g else "") + f"{judul}\nklik untuk pilih")
            prev.mousePressEvent = lambda ev, k=key, j=judul: (
                self._pilih_ilustrasi(k, j) if ev.button() == Qt.MouseButton.LeftButton else None
            )
            sl.addWidget(prev)

            bar = QHBoxLayout()
            l_j = QLabel(judul)
            l_j.setStyleSheet("font-size: 12px; font-weight: 600;")
            bar.addWidget(l_j, 1)
            if g and (self.cfg.get("gambar", {}).get(p["path"], {}).get("ilustrasi") or {}).get(key):
                bx = ui.buat_tombol("✕", lambda _=False, k=key, j=judul: self._hapus_ilustrasi(k, j), gaya="bahaya")
                bx.setStyleSheet("padding: 2px 8px; font-size: 11px;")
                bar.addWidget(bx)
            sl.addLayout(bar)
            self.grid_gbr.addWidget(sel, 0, i)
            self.grid_gbr.setColumnStretch(i, 1)

    def _pilih_ilustrasi(self, key, judul):
        p = self._paket_gbr()
        if not p:
            return
        f, _ = QFileDialog.getOpenFileName(
            self, f"Pilih gambar {judul} — {p['label'] or os.path.basename(p['path'])}", "",
            "Gambar (*.png *.jpg *.jpeg *.bmp)",
        )
        if not f:
            return
        self._gambar_paket(p["path"]).setdefault("ilustrasi", {})[key] = os.path.normpath(f)
        self._simpan()
        self._muat_paket()

    def _hapus_ilustrasi(self, key, judul):
        p = self._paket_gbr()
        if not p or not ui.tanya_ya_tidak(
                self, "Ilustrasi", f"Lepas gambar {judul} dari paket ini?\n(File gambarnya tidak dihapus.)"):
            return
        self._gambar_paket(p["path"]).setdefault("ilustrasi", {}).pop(key, None)
        self._simpan()
        self._muat_paket()

    def simpan_data(self, diam=False):
        tgl = self.ed_k["tgl_spk"].text().strip()
        if tgl and bl.parse_tgl(tgl) is None:
            ui.galat(self, "Tanggal SPK", f"Tanggal SPK tidak dikenali: '{tgl}'.\nTulis seperti: 05 Juni 2026")
            self.nb.select(1)
            return False
        dp = self.dir_proyek
        os.makedirs(dp, exist_ok=True)
        baris = [f"{lbl:<25}: {' '.join(self.ed_k[key].text().split())}" for lbl, key, _ in FIELD_KONTRAK]
        with open(os.path.join(dp, bl.FORM_KONTRAK), "w", encoding="utf-8") as f:
            f.write("# Dibuat otomatis oleh GUI Laporan Pengawasan.\n\n" + "\n".join(baris) + "\n")
        konf = {}
        for p in (os.path.join(dp, "konfigurasi_laporan.json"), os.path.join(SKILL_DIR, "konfigurasi_laporan.json")):
            if os.path.exists(p):
                konf = _baca_json(p, {})
                if konf:
                    break
        konf.setdefault("catatan_mingguan", {})
        konf["catatan_mingguan"]["default"] = self.e_catatan.text().strip()
        konf["kendala"] = [x.strip() for x in self.t_kendala.toPlainText().splitlines() if x.strip()]
        with open(os.path.join(dp, "konfigurasi_laporan.json"), "w", encoding="utf-8") as f:
            json.dump(konf, f, ensure_ascii=False, indent=2)
        kurang = [lbl.lower() for lbl, key, _ in LOGO
                  if not (self.ed_logo[key].text().strip() and os.path.exists(self.ed_logo[key].text().strip()))]
        self._simpan()
        if not diam:
            self._tulis("Data kontrak, catatan & logo disimpan.\n", "ok")
        if kurang:
            self._tulis("Perhatian: belum ada " + ", ".join(kurang) + " (bagian itu dikosongkan di laporan).\n", "warn")
        if not self._kontrak_terisi():
            self._tulis("Perhatian: Pekerjaan / Konsultan Pengawas belum diisi; diambil dari laporan fisik.\n", "warn")
        return True

    # ------------------------------------------------------------ daftar paket fisik
    def pilih_folder(self, ed, judul):
        awal = ed.text() or getattr(self, "_fisik_awal", "") or os.path.expanduser("~")
        if not os.path.isdir(awal):
            awal = os.path.dirname(awal)
        p = QFileDialog.getExistingDirectory(self, f"Pilih {judul.lower()}", awal if os.path.isdir(awal) else "")
        if p:
            ed.setText(os.path.normpath(p))

    def _tambah_file(self):
        awal = self.paket[-1]["path"] if self.paket else os.path.expanduser("~")
        awal = awal if os.path.isdir(awal) else os.path.dirname(awal)
        pilih, _ = QFileDialog.getOpenFileNames(
            self, "Pilih file laporan fisik", awal if os.path.isdir(awal) else "", "Excel (*.xlsx *.xlsm)",
        )
        ada = {os.path.normcase(p["path"]) for p in self.paket}
        salah = []
        for p in pilih:
            p = os.path.normpath(p)
            if os.path.normcase(p) in ada:
                continue
            if not bl.adalah_laporan_fisik(p):
                salah.append(os.path.basename(p))
                continue
            if self._mode_val == "satu":
                for x in self.cfg.get("fisik_file", []):
                    x["dipilih"] = False
            self.cfg.setdefault("fisik_file", []).append({"path": p, "dipilih": True})
        if salah:
            ui.peringatan(self, "Laporan Fisik", "Bukan laporan fisik (tidak ada sheet Laporan Mingguan):\n\n" + "\n".join(salah))
        self._muat_paket()

    def _hapus_file(self):
        r = self.tv.currentRow()
        if not (0 <= r < len(self.paket)):
            ui.info(self, "Laporan Fisik", "Klik dulu baris file yang mau dihapus dari daftar.")
            return
        p = self.paket[r]["path"]
        self.cfg["fisik_file"] = [x for x in self.cfg.get("fisik_file", []) if x["path"] != p]
        self.cfg.get("gambar", {}).pop(p, None)
        self._muat_paket()

    def _muat_paket(self):
        daftar = self.cfg.setdefault("fisik_file", [])
        self._rujukan()
        self.paket = []
        self.tv.setRowCount(0)
        kurang = 0
        for i, x in enumerate(daftar):
            p = {"path": x["path"], "dipilih": x.get("dipilih", True), "label": bl._label_file(x["path"]),
                 "ada": os.path.exists(x["path"]), "gambar": {k: False for k, _ in GAMBAR_PAKET}, "minggu": [],
                 "n_foto": 0, "n_real": None, "kontrak": {}}
            if p["ada"]:
                try:
                    import jadwal as jd
                    p["kontrak"] = jd.data_database(x["path"])
                except Exception:  # noqa: BLE001
                    pass
                folders = [f_ for f_ in bl.paket_dari_file([x["path"]], data_app=self.dir_proyek)[0]["src"] if f_]
                p["gambar"] = {k: bool(bl.cari_gambar_di(folders, k)) for k, _ in GAMBAR_PAKET}
                for kk in range(1, len(bl.ROMAWI)):
                    ft = bl.foto_minggu(folders, kk)
                    if ft:
                        p["minggu"].append(kk)
                        p["n_foto"] += len(ft)
                try:
                    import laporan_fisik as lf
                    p["n_real"] = len(lf.minggu_tersedia(x["path"]))
                except Exception:  # noqa: BLE001
                    pass
            self.paket.append(p)
            g = p["gambar"]
            n_gbr = sum(1 for v in g.values() if v)
            teks_gbr = f"✔ {n_gbr}/4 lengkap" if n_gbr == 4 else (f"{n_gbr}/4 terisi" if n_gbr else "Belum ada")
            foto = f"✔ Mg {rentang(p['minggu'])} ({p['n_foto']} foto)" if p["minggu"] else "Belum ada"
            lengkap = p["ada"] and g["1_denah"] and g["peta_lokasi"] and p["minggu"]
            kurang += not lengkap

            self.tv.insertRow(i)
            vals = (
                "☑" if p["dipilih"] else "☐", p["label"],
                os.path.basename(x["path"]) if p["ada"] else "⚠ file tidak ada",
                f"{p['n_real']} minggu" if p["n_real"] is not None else "—",
                teks_gbr, foto,
            )
            for c, ((_, _, _, anc), val) in enumerate(zip(self._kol_paket, vals)):
                self.tv.setItem(i, c, ui.item_tabel(val, anc))
            self._warnai(i, lengkap)

        if not daftar:
            t = "Belum ada file. Klik '+ Tambah File' untuk memilih Excel laporan fisik."
        else:
            t = (f"{len(daftar)} file  ·  Output: {self.folder_output()}"
                 + (f"  ·  {kurang} paket belum lengkap gambar/foto (boleh menyusul)" if kurang else ""))
        self.lbl_fisik.setText(t)
        self._ingat_pilihan()
        self._isi_paket_gbr()
        self._label_proyek()

    def _segarkan_warna_paket(self):
        for i in range(len(self.paket)):
            self._warnai(i)

    def _warnai(self, i, lengkap=None):
        p = self.paket[i]
        if lengkap is None:
            lengkap = p["ada"] and p["gambar"]["1_denah"] and p["gambar"]["peta_lokasi"] and p["minggu"]
        fg = (ui.warna("BAHAYA") if not p["ada"] else
              ui.warna("REDUP") if not p["dipilih"] else
              ("#B45F06" if not ui.apakah_gelap() else ui.warna("PERINGATAN")) if not lengkap else ui.warna("TEKS"))
        for c in range(len(self._kol_paket)):
            it = self.tv.item(i, c)
            if it:
                it.setForeground(QColor(fg))
        it0 = self.tv.item(i, 0)
        if it0:
            it0.setText("☑" if p["dipilih"] else "☐")

    def _paket_baris_atau_aktif(self):
        r = self.tv.currentRow()
        if 0 <= r < len(self.paket) and self.paket[r]["ada"]:
            return self.paket[r]
        for p in self.paket:
            if p["dipilih"] and p["ada"]:
                return p
        for p in self.paket:
            if p["ada"]:
                return p
        return None

    def _foto_paket_terpilih(self):
        p = self._paket_baris_atau_aktif()
        if not p:
            ui.info(self, "Foto Dokumentasi", "Tambah atau pilih file laporan fisik terlebih dulu.")
            return
        JendelaFoto(self, p["path"], p["label"], parent=self).exec()

    def _ilustrasi_paket_terpilih(self):
        p = self._paket_baris_atau_aktif()
        if not p:
            ui.info(self, "Ilustrasi & Peta", "Tambah atau pilih file laporan fisik terlebih dulu.")
            return
        self.cb_paket_gbr.setCurrentText(self._nama_paket_gbr(p))
        self._tampil_ilustrasi()
        self.nb.select(1)
        if hasattr(self, "_sc_peng") and hasattr(self, "_g_ilustrasi"):
            QTimer.singleShot(0, lambda: self._sc_peng.ensureWidgetVisible(self._g_ilustrasi))

    def _klik_paket(self, row, col):
        if not (0 <= row < len(self.paket)):
            return
        if col == 0:
            p = self.paket[row]
            p["dipilih"] = not p["dipilih"]
            if p["dipilih"] and self._mode_val == "satu":
                for j, q in enumerate(self.paket):
                    if j != row and q["dipilih"]:
                        q["dipilih"] = False
                        self._warnai(j)
            self._warnai(row)
            self._ingat_pilihan()
        elif col == 4 and self.paket[row]["ada"]:
            self.cb_paket_gbr.setCurrentText(self._nama_paket_gbr(self.paket[row]))
            self._tampil_ilustrasi()
            self.nb.select(1)
            if hasattr(self, "_sc_peng") and hasattr(self, "_g_ilustrasi"):
                QTimer.singleShot(0, lambda: self._sc_peng.ensureWidgetVisible(self._g_ilustrasi))
        elif col == 5 and self.paket[row]["ada"]:
            p = self.paket[row]
            JendelaFoto(self, p["path"], p["label"], parent=self).exec()

    def _ganti_mode(self, mode):
        self._mode_val = mode
        self.cfg["mode_paket"] = mode
        if mode == "satu":
            pilih = [i for i, p in enumerate(self.paket) if p["dipilih"]]
            for i in pilih[1:]:
                self.paket[i]["dipilih"] = False
                self._warnai(i)
        self._ingat_pilihan()

    def _ingat_pilihan(self):
        for p, x in zip(self.paket, self.cfg.get("fisik_file", [])):
            x["dipilih"] = p["dipilih"]
        n = sum(p["dipilih"] and p["ada"] for p in self.paket)
        self.lbl_paket.setText(f"Paket terpilih: {n} dari {len(self.paket)}"
                               + ("" if n else "  — tambah / centang minimal 1 file laporan fisik"))
        self.lbl_paket.setStyleSheet(f"color: {ui.warna('REDUP' if n else 'BAHAYA')}; font-size: 12px;")
        self._muat_antrean_pengawasan()

    def _ganti_format_dokumen(self, idx, _teks=""):
        self._fmt_val = self._peta_fmt[idx]
        self.cfg["format"] = self._fmt_val

    def paket_terpilih(self):
        return [p["path"] for p in self.paket if p["dipilih"] and p["ada"]]

    def _pilih_output(self):
        d = QFileDialog.getExistingDirectory(self, "Folder tempat menyimpan hasil laporan pengawasan",
                                             self.folder_output() or "")
        if d:
            self.e_output.setText(d)

    def folder_output(self):
        out = (self.e_output.text().strip() if hasattr(self, "e_output")
               else str(self.cfg.get("output", "") or "").strip())
        if out:
            return out
        f = self.paket_terpilih() or [p["path"] for p in self.paket]
        return os.path.join(os.path.dirname(f[0]), "LAPORAN PENGAWASAN") if f else ""

    # ------------------------------------------------------------ AI lokal
    def cek_ollama(self):
        def kerja():
            try:
                with urllib.request.urlopen(OLLAMA_URL + "/api/tags", timeout=3) as r:
                    model = sorted(m["name"] for m in json.loads(r.read())["models"])
                self._sig_ai.emit(True, model)
            except Exception:
                self._sig_ai.emit(False, [])

        threading.Thread(target=kerja, daemon=True).start()

    def _status_ai(self, aktif, model):
        self._ai_terakhir = (aktif, model)
        pilih = self.cb_model.currentText()
        self.cb_model.blockSignals(True)
        self.cb_model.clear()
        self.cb_model.addItems([TANPA_AI] + model + [m for m in MODEL_SARAN if m not in model])
        self.cb_model.setCurrentText(pilih)
        self.cb_model.blockSignals(False)

        if pilih == TANPA_AI:
            self.lbl_ai.setText("● Narasi memakai kalimat baku (tanpa AI)")
            self.lbl_ai.setStyleSheet(f"color: {ui.warna('REDUP')}; font-size: 11px;")
            self.grup_ai.set_ringkas("● Tanpa AI (kalimat baku)")
        elif aktif:
            ada = pilih in model or f"{pilih}:latest" in model
            self.lbl_ai.setText(f"● Ollama aktif — {len(model)} model terpasang"
                                + ("" if ada else f"  (model '{pilih}' belum diunduh)"))
            self.lbl_ai.setStyleSheet(f"color: {ui.warna('SUKSES' if ada else 'PERINGATAN')}; font-size: 11px;")
            self.grup_ai.set_ringkas(f"● Aktif · {pilih}" if ada else f"● Aktif · {pilih} (belum diunduh)")
        else:
            self.lbl_ai.setText("● Ollama tidak aktif — buka aplikasi Ollama, atau pilih Tanpa AI")
            self.lbl_ai.setStyleSheet(f"color: {ui.warna('BAHAYA')}; font-size: 11px;")
            self.grup_ai.set_ringkas("● Ollama tidak aktif")

    def unduh_model(self):
        m = self.cb_model.currentText().strip()
        if not m or m == TANPA_AI:
            ui.info(self, "Model", "Pilih/ketik nama model dulu, mis. qwen3:4b-instruct")
            return
        exe = "ollama"
        if IS_WIN:
            kand = os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs", "Ollama", "ollama.exe")
            if os.path.exists(kand):
                exe = kand
        self.jalankan(["pull", m], f"Unduh model {m}", exe=exe)

    # ------------------------------------------------------------ aksi buat laporan
    def _siap(self):
        if self._mode_val == "satu" and len(self.paket_terpilih()) > 1:
            ui.galat(self, "Laporan Fisik", "Mode 'Satu Paket': centang satu file saja di 'File Referensi (Laporan Fisik)', atau pilih mode 'Gabungan'.")
            self.nb.select(1)
            return False
        if not self.paket_terpilih():
            ui.galat(self, "Laporan Fisik", "Tambah / centang minimal satu file laporan fisik di tab 'Data & Pengaturan Proyek'.")
            self.nb.select(1)
            return False
        return self.simpan_data(diam=True)

    def _arg(self):
        a = ["--data-app", self.dir_proyek]
        for p in self.paket_terpilih():
            a += ["--file", p]
        return a

    def _tersedia(self, jenis):
        hasil, self._mg_bulan = {}, {}
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            for path in self.paket_terpilih():
                try:
                    d = bl.hitung(bl.baca_laporan_fisik(path), dict(bl.KONFIG_DEFAULT))
                except Exception as e:  # noqa: BLE001
                    ui.galat(self, "Periode", f"Gagal membaca {os.path.basename(path)}:\n{e}")
                    return []
                n = len(d["real"])
                if jenis == "mingguan":
                    for k in range(1, n + 1):
                        w = d["minggu"][k - 1]
                        hasil.setdefault(k, f"Minggu ke-{bl.ROMAWI[k]}   {bl.periode(w['mulai'], w['sampai'])}"
                                            f"   — realisasi {d['real'][k - 1]['total']:.3f}%".replace(".", ","))
                else:
                    for b, info, _, real in bl.minggu_per_bulan(d, n):
                        self._mg_bulan.setdefault(b, set()).update(i + 1 for i in real)
                        hasil.setdefault(b, f"Bulan ke-{bl.ROMAWI[b]}   {bl.periode(info['mulai'], info['sampai'])}"
                                            f"   — minggu {real[0] + 1}–{real[-1] + 1}")
        finally:
            QApplication.restoreOverrideCursor()
        return sorted(hasil.items())

    # ------------------------------------------------------------ antrean pekerjaan pengawasan
    def _analisis_pekerjaan_pengawasan(self):
        paths = self.paket_terpilih()
        if not paths:
            return None
        d_list = []
        for p in paths:
            try:
                d_list.append(bl.hitung(bl.baca_laporan_fisik(p), dict(bl.KONFIG_DEFAULT)))
            except Exception:  # noqa: BLE001
                return None
        if not d_list:
            return None
        n_jadwal = max(len(d["minggu"]) for d in d_list)
        n_real = max(len(d["real"]) for d in d_list)
        progres_akhir = min(d["progres_akhir"] for d in d_list)
        proyek_selesai = bool(n_jadwal and (n_real >= n_jadwal or progres_akhir >= 99.999))

        ex = self._excel_pengawasan_utama()
        ex_info = bl.daftar_sheet_excel(ex) if ex else {"minggu": [], "bulan": []}
        sudah_mg = set(ex_info["minggu"])
        sudah_bl = set(ex_info["bulan"])
        belum_mg = [k for k in range(1, n_real + 1) if k not in sudah_mg]

        bulan_map = bl.minggu_per_bulan(d_list[0], n_real)
        semua_mg_nanti = sudah_mg | set(belum_mg)
        bulan_siap = []
        for idx_b, (b, _info, jdw, real) in enumerate(bulan_map):
            lengkap_jadwal = len(real) >= len(jdw) and all((i + 1) in semua_mg_nanti for i in jdw)
            akhir_partial = proyek_selesai and (idx_b == len(bulan_map) - 1) and all((i + 1) in semua_mg_nanti for i in real)
            if lengkap_jadwal or akhir_partial:
                bulan_siap.append(b)
        belum_bl = [b for b in bulan_siap if b not in sudah_bl]

        out_dir = self.folder_output()
        sudah_akhir = bool(self.cfg.get("akhir_n_real") and self.cfg.get("akhir_n_real") == n_real and n_real > 0)
        if not sudah_akhir and out_dir and os.path.isdir(out_dir):
            if any(nm.startswith("Laporan Akhir") and nm.lower().endswith(".pdf") for nm in os.listdir(out_dir)):
                sudah_akhir = proyek_selesai

        sudah_ppt_mg, sudah_ppt_bl = set(), set()
        pptx_dir = os.path.join(out_dir, "PRESENTASI") if out_dir else ""
        if pptx_dir and os.path.isdir(pptx_dir):
            files_p = [f for f in os.listdir(pptx_dir) if f.lower().endswith(".pptx")]
            for k in range(1, n_real + 1):
                rom = bl.ROMAWI[k]
                if any(f"Presentasi Mingguan {rom} " in f or f.startswith(f"Presentasi Mingguan {rom}.") for f in files_p):
                    sudah_ppt_mg.add(k)
            for b, *_ in bulan_map:
                rom = bl.ROMAWI[b]
                if any(f"Presentasi Bulanan {rom} " in f or f.startswith(f"Presentasi Bulanan {rom}.") for f in files_p):
                    sudah_ppt_bl.add(b)
        belum_ppt_mg = [k for k in range(1, n_real + 1) if k not in sudah_ppt_mg]
        belum_ppt_bl = [b for b in bulan_siap if b not in sudah_ppt_bl]

        return {
            "n_jadwal": n_jadwal, "n_real": n_real, "progres_akhir": progres_akhir,
            "proyek_selesai": proyek_selesai, "excel": ex,
            "sudah_mg": sudah_mg, "sudah_bl": sudah_bl,
            "belum_mg": belum_mg, "bulan_map": bulan_map, "bulan_siap": bulan_siap, "belum_bl": belum_bl,
            "sudah_akhir": sudah_akhir, "perlu_akhir": proyek_selesai and not sudah_akhir,
            "belum_ppt_mg": belum_ppt_mg, "belum_ppt_bl": belum_ppt_bl,
        }

    def _muat_antrean_pengawasan(self):
        if not hasattr(self, "_pil_q"):
            return
        info = self._analisis_pekerjaan_pengawasan()
        self._antrean_info = info
        if not info:
            self._pil_prog_peng.atur("Belum ada file fisik", "KARTU_2", "REDUP")
            for k_ in ("mingguan", "bulanan", "akhir", "ppt"):
                self._pil_q[k_].atur("Menunggu file fisik", "KARTU_2", "REDUP")
            self.lbl_antrean.setText("Pilih file laporan fisik di tab 'Data & Pengaturan Proyek' untuk melihat pekerjaan yang belum dikerjakan.")
            self.b_kerjakan_otomatis.setEnabled(False)
            return

        n_real, n_jd = info["n_real"], info["n_jadwal"]
        pct = f"{info['progres_akhir']:.1f}%".replace(".", ",")
        self._pil_prog_peng.atur(
            f"Realisasi Mg {n_real}/{n_jd} · {pct}",
            "SUKSES_LEMBUT" if info["proyek_selesai"] else "AKSEN_LEMBUT",
            "SUKSES" if info["proyek_selesai"] else "AKSEN",
        )

        # 1. Mingguan
        if info["belum_mg"]:
            self._pil_q["mingguan"].atur(f"Belum: Mg {rentang(info['belum_mg'])}", "AKSEN_LEMBUT", "AKSEN")
        elif n_real:
            self._pil_q["mingguan"].atur(f"✓ Mg {rentang(sorted(info['sudah_mg']))}", "SUKSES_LEMBUT", "SUKSES")
        else:
            self._pil_q["mingguan"].atur("Belum ada realisasi", "KARTU_2", "REDUP")

        # 2. Bulanan
        if info["belum_bl"]:
            tag_ot = "Otomatis: " if info["belum_mg"] else "Belum: "
            self._pil_q["bulanan"].atur(f"{tag_ot}Bln {rentang(info['belum_bl'])}", "AKSEN_LEMBUT", "AKSEN")
        elif info["bulan_siap"]:
            self._pil_q["bulanan"].atur(f"✓ Bln {rentang(info['bulan_siap'])}", "SUKSES_LEMBUT", "SUKSES")
        elif info["bulan_map"]:
            self._pil_q["bulanan"].atur("Menunggu minggu bulan lengkap", "KARTU_2", "REDUP")
        else:
            self._pil_q["bulanan"].atur("Menunggu mingguan", "KARTU_2", "REDUP")

        # 3. Akhir
        if info["perlu_akhir"]:
            self._pil_q["akhir"].atur("Otomatis siap dibuat!", "SUKSES_LEMBUT", "SUKSES")
        elif info["sudah_akhir"]:
            self._pil_q["akhir"].atur("✓ Sudah dibuat", "SUKSES_LEMBUT", "SUKSES")
        else:
            self._pil_q["akhir"].atur(f"Menunggu selesai ({n_real}/{n_jd} mg)", "KARTU_2", "REDUP")

        # 4. PPT
        p_mg, p_bl = info["belum_ppt_mg"], info["belum_ppt_bl"]
        if p_mg or p_bl:
            bag_p = []
            if p_mg:
                bag_p.append(f"Mg {rentang(p_mg)}")
            if p_bl:
                bag_p.append(f"Bln {rentang(p_bl)}")
            self._pil_q["ppt"].atur("Belum: " + ", ".join(bag_p), "TEAL_LEMBUT", "TEAL")
        elif n_real:
            self._pil_q["ppt"].atur("✓ PPT lengkap", "SUKSES_LEMBUT", "SUKSES")
        else:
            self._pil_q["ppt"].atur("Belum ada data", "KARTU_2", "REDUP")

        self._segarkan_teks_antrean()

    def _segarkan_teks_antrean(self):
        if not hasattr(self, "lbl_antrean"):
            return
        info = self._antrean_info
        if not info:
            self.b_kerjakan_otomatis.setEnabled(False)
            return
        urutan = []
        if info["belum_mg"]:
            urutan.append(f"Mingguan (Mg {rentang(info['belum_mg'])})")
        if info["belum_bl"]:
            urutan.append(f"Bulanan (Bln {rentang(info['belum_bl'])})")
        if info["perlu_akhir"]:
            urutan.append("Laporan Akhir")
        if info["belum_ppt_mg"]:
            urutan.append(f"PPT Mingguan (Mg {rentang(info['belum_ppt_mg'])})")
        if info["belum_ppt_bl"]:
            urutan.append(f"PPT Bulanan (Bln {rentang(info['belum_ppt_bl'])})")
        if urutan:
            self.lbl_antrean.setText("Urutan otomatis:  " + "  →  ".join(urutan))
            self.b_kerjakan_otomatis.setEnabled(True)
        else:
            self.lbl_antrean.setText("Semua pekerjaan yang siap sudah dikerjakan (atau belum ada minggu baru).")
            self.b_kerjakan_otomatis.setEnabled(False)

    def _antrean_ppt(self, info):
        csv = lambda xs: ",".join(str(x) for x in xs)
        m = self.cb_model.currentText().strip()
        ai = ["--ai", "tanpa"] if (not m or m == TANPA_AI) else ["--ai", "ollama", "--model", m]
        out_ppt = os.path.join(self.folder_output(), "PRESENTASI")
        items = []
        if info["belum_ppt_mg"]:
            spec_pm = csv(info["belum_ppt_mg"])
            items.append((
                [os.path.join(HERE, "buat_ppt.py")] + self._arg() + ["--mingguan", spec_pm] + ai + ["--output", out_ppt],
                f"PPT Mingguan (Mg {rentang(info['belum_ppt_mg'])})",
                None,
                f"PPT mingguan {spec_pm}",
                ("ppt_mingguan", info["n_real"]),
            ))
        if info["belum_ppt_bl"]:
            spec_pb = csv(info["belum_ppt_bl"])
            items.append((
                [os.path.join(HERE, "buat_ppt.py")] + self._arg() + ["--bulanan", spec_pb] + ai + ["--output", out_ppt],
                f"PPT Bulanan (Bln {rentang(info['belum_ppt_bl'])})",
                None,
                f"PPT bulanan {spec_pb}",
                ("ppt_bulanan", info["n_real"]),
            ))
        return items

    def _ppt_otomatis(self):
        if not self._siap():
            return
        info = self._analisis_pekerjaan_pengawasan()
        antrean = self._antrean_ppt(info) if info else []
        if not antrean:
            self.ppt_mingguan()
            return
        rincian = "\n".join(f"{i}. {j}" for i, (_, j, _, _, _) in enumerate(antrean, 1))
        if not ui.tanya_ok_batal(self, "Presentasi PPT", f"Buat presentasi PPT yang belum ada:\n\n{rincian}\n\nLanjut?"):
            return
        self._antrean = antrean[1:]
        args, judul, hasil, riw, meta = antrean[0]
        self._riwayat = riw
        self._meta_proses = meta
        self.jalankan(args, judul, hasil)

    def _kerjakan_berurutan(self):
        if not self._siap():
            return
        info = self._analisis_pekerjaan_pengawasan()
        if not info:
            return
        csv = lambda xs: ",".join(str(x) for x in xs)
        antrean = []
        butuh_win = False
        fmt = self._fmt_val
        fmt_arg = ["--tanpa-pdf"] if fmt == "excel" else (["--hanya-pdf"] if fmt == "pdf" else [])

        if info["belum_mg"]:
            spec = csv(info["belum_mg"])
            antrean.append((
                [os.path.join(HERE, "buat_laporan.py")] + self._arg() + ["--output", self.folder_output(),
                                                                        "--jenis", "mingguan", "--minggu", spec] + fmt_arg,
                f"Laporan Mingguan (Mg {rentang(info['belum_mg'])})",
                None,
                f"Laporan mingguan {spec}",
                ("mingguan", info["n_real"]),
            ))
            butuh_win = True

        if info["belum_bl"]:
            spec_b = csv(info["belum_bl"])
            antrean.append((
                [os.path.join(HERE, "buat_laporan.py")] + self._arg() + ["--output", self.folder_output(),
                                                                        "--jenis", "bulanan", "--bulan", spec_b] + fmt_arg,
                f"Laporan Bulanan (Bln {rentang(info['belum_bl'])})",
                None,
                f"Laporan bulanan {spec_b}",
                ("bulanan", info["n_real"]),
            ))
            butuh_win = True

        if info["perlu_akhir"]:
            antrean.append((
                [os.path.join(HERE, "buat_laporan.py")] + self._arg() + ["--output", self.folder_output(),
                                                                        "--jenis", "akhir"] + fmt_arg,
                "Laporan Akhir",
                None,
                "Laporan akhir",
                ("akhir", info["n_real"]),
            ))
            butuh_win = True

        antrean.extend(self._antrean_ppt(info))

        if not antrean:
            ui.info(self, "Berurutan", "Tidak ada pekerjaan yang siap dijalankan saat ini.")
            return
        if butuh_win and not IS_WIN:
            ui.peringatan(self, "Butuh Windows", "Laporan Excel/Word/PDF butuh Windows + Microsoft Excel & Word.")
            return
        rincian = "\n".join(f"{i}. {j}" for i, (_, j, _, _, _) in enumerate(antrean, 1))
        if not ui.tanya_ok_batal(
                self, "Kerjakan Berurutan",
                f"Akan dijalankan {len(antrean)} tahap secara otomatis:\n\n{rincian}\n\n"
                "Tutup file Excel/Word hasil sebelumnya bila terbuka. Lanjut?"):
            return
        self._antrean = antrean[1:]
        args, judul, hasil, riw, meta = antrean[0]
        self._riwayat = riw
        self._meta_proses = meta
        self.jalankan(args, judul, hasil)

    def _pilih_periode(self, jenis, lanjut, info_excel=False):
        daftar = self._tersedia(jenis)
        if not daftar:
            ui.peringatan(self, "Periode", f"Belum ada {'minggu' if jenis == 'mingguan' else 'bulan'} dengan "
                          "realisasi di laporan fisik terpilih.")
            return
        sudah = None
        if info_excel:
            ex = self._excel_pengawasan_utama()
            if ex:
                inf = bl.daftar_sheet_excel(ex)
                sudah = inf["minggu"] if jenis == "mingguan" else inf["bulan"]
        DialogPeriode(self, jenis, daftar, self._mg_bulan, lanjut, sudah_ada=sudah, parent=self).exec()

    def laporan(self, jenis):
        if not self._siap():
            return
        if not IS_WIN:
            ui.peringatan(self, "Butuh Windows", "Laporan Excel/Word/PDF butuh Windows + Microsoft Excel & Word.")
            return
        if jenis in ("mingguan", "bulanan"):
            self._pilih_periode(jenis, lambda spec: self._laporan(jenis, spec), info_excel=True)
        else:
            self._laporan(jenis, None)

    def _laporan(self, jenis, spec):
        args = [os.path.join(HERE, "buat_laporan.py")] + self._arg() + ["--output", self.folder_output(),
                                                                       "--jenis", jenis]
        if spec:
            args += ["--minggu" if jenis == "mingguan" else "--bulan", spec]
        fmt = self._fmt_val
        if fmt == "excel":
            args.append("--tanpa-pdf")
        elif fmt == "pdf":
            args.append("--hanya-pdf")
        if not ui.tanya_ok_batal(self, f"Laporan {jenis}",
                                 "Tutup dulu file Excel/Word hasil sebelumnya yang masih terbuka.\n\nLanjut?"):
            return
        hasil = os.path.join(self.folder_output(), bl.nama_hasil("Laporan Pengawasan", self.folder_output(), ".pdf")) \
            if jenis == "lengkap" and fmt != "excel" else None
        self._riwayat = f"Laporan {jenis}" + (f" {spec}" if spec else "")
        self._meta_proses = (jenis, (self._antrean_info or {}).get("n_real"))
        self.jalankan(args, f"Laporan {jenis}", hasil)

    def _ppt(self, jenis):
        if not self._siap():
            return

        def lanjut(spec):
            m = self.cb_model.currentText().strip()
            ai = ["--ai", "tanpa"] if (not m or m == TANPA_AI) else ["--ai", "ollama", "--model", m]
            args = ([os.path.join(HERE, "buat_ppt.py")] + self._arg() + [f"--{jenis}", spec] + ai
                    + ["--output", os.path.join(self.folder_output(), "PRESENTASI")])
            self._riwayat = f"PPT {jenis} {spec}"
            self.jalankan(args, f"PPT {jenis}")

        self._pilih_periode(jenis, lanjut)

    def ppt_mingguan(self):
        self._ppt("mingguan")

    def ppt_bulanan(self):
        self._ppt("bulanan")

    # ------------------------------------------------------------ proses
    def _buka_path(self, path):
        buka(path)

    def jalankan(self, args, judul, hasil=None, exe=None):
        if self.proses:
            ui.info(self, "Sedang Berjalan", "Tunggu proses sebelumnya selesai.")
            return
        self._toggle_log(True)
        self._tulis(f"\n▶ {judul}\n", "info")
        self.judul_proses, self.log_proses = judul, []
        self.lbl_status_log.setText(f"▶  Memproses {judul}…")
        self.lbl_status_log.setStyleSheet(f"color: {ui.warna('AKSEN')}; font-weight: 600;")
        if FROZEN and not exe:
            modul = os.path.splitext(os.path.basename(args[0]))[0]
            self.proses = ProsesDalam(self._sig_baris.emit, self._sig_selesai.emit, modul, args[1:], hasil)
            self._sibuk(True)
            self.b_stop.setEnabled(False)
            return
        cmd = ([exe] if exe else [python_exe(), "-u"]) + args
        env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUNBUFFERED="1")
        try:
            self.proses = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, env=env,
                                           cwd=SKILL_DIR, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        except FileNotFoundError as e:
            self._tulis(f"Gagal menjalankan: {e}\n", "err")
            self.lbl_status_log.setText("✖  Gagal menjalankan proses")
            self.lbl_status_log.setStyleSheet(f"color: {ui.warna('BAHAYA')}; font-weight: 600;")
            self.proses = None
            return
        self._sibuk(True)
        threading.Thread(target=self._pembaca, args=(self.proses, hasil), daemon=True).start()

    def _pembaca(self, p, hasil):
        buf = b""
        while True:
            ch = p.stdout.read(1)
            if not ch:
                break
            if ch in (b"\n", b"\r"):
                if buf:
                    self._sig_baris.emit(RE_ANSI.sub("", buf.decode("utf-8", "replace")).rstrip(), ch == b"\r")
                buf = b""
            else:
                buf += ch
        if buf:
            self._sig_baris.emit(RE_ANSI.sub("", buf.decode("utf-8", "replace")).rstrip(), False)
        self._sig_selesai.emit(p.wait(), hasil)

    def _baris(self, teks, progres):
        if not teks.strip():
            return
        progres = progres or bool(re.search(r"\d+%\s*▕|pulling .*\d+%", teks))
        if self.baris_progres and progres:
            cur = self.log.textCursor()
            cur.movePosition(QTextCursor.MoveOperation.End)
            cur.select(QTextCursor.SelectionType.BlockUnderCursor)
            cur.removeSelectedText()
            cur.deletePreviousChar()
        getattr(self, "log_proses", []).append(teks)
        tag = ("err" if re.search(r"Traceback|Error|GAGAL|TIDAK DITEMUKAN|tidak bisa", teks) else
               "warn" if teks.lstrip().startswith("*") else "ok" if teks.startswith("Selesai") else None)
        self._tulis(teks + "\n", tag)
        self.baris_progres = progres
        m = re.match(r"Selesai: (.+?\.(?:pptx|pdf))", teks)
        if m:
            self.file_terakhir = m.group(1).strip()

    def _selesai(self, kode, hasil):
        self.proses = None
        self.baris_progres = False
        self._sibuk(False)
        riwayat, self._riwayat = getattr(self, "_riwayat", None), None
        meta, self._meta_proses = getattr(self, "_meta_proses", None), None
        if kode == 0 and riwayat:
            try:
                self._catat_riwayat(riwayat)
            except Exception:  # noqa: BLE001
                pass
        if kode == 0:
            if hasil and os.path.exists(hasil):
                self.file_terakhir = hasil
            if self.halaman == "pengawasan":
                if meta and meta[0] in ("akhir", "lengkap") and meta[1]:
                    self.cfg["akhir_n_real"] = meta[1]
                ex = self._excel_pengawasan_utama()
                if ex:
                    self.cfg["excel_hasil"] = ex
                    self._simpan()
                self._label_proyek()
                self._segarkan_dash_pengawasan()
                self._muat_antrean_pengawasan()
            elif self.halaman == "fisik" and self._job_data_fisik:
                self.muat_data_fisik()
                out = (self.kt_fisik.data or {}).get("output") or ""
                if out and os.path.exists(out):
                    self.fisik_data["file_kerja"] = out
                self.fisik_data["riwayat"] = {
                    "laporan": getattr(self, "judul_proses", "Laporan Fisik"),
                    "waktu": dt.datetime.now().strftime("%d/%m/%Y %H:%M"),
                }
                self.simpan_fisik()
            elif self.halaman == "fisik":
                fk = hasil if (hasil and str(hasil).lower().endswith((".xlsx", ".xlsm")) and os.path.exists(hasil)) else ""
                if not fk:
                    for b_log in reversed(getattr(self, "log_proses", [])):
                        m_x = re.match(r"Selesai(?:\s+semua.*)?:\s*(.+?\.xls[xm])$", b_log.strip(), re.I)
                        if m_x and os.path.exists(m_x.group(1).strip()):
                            fk = m_x.group(1).strip()
                            break
                if fk:
                    self.fisik_data["file_kerja"] = fk
                self.fisik_data["riwayat"] = {
                    "laporan": getattr(self, "judul_proses", "Laporan Fisik"),
                    "waktu": dt.datetime.now().strftime("%d/%m/%Y %H:%M"),
                }
                self.simpan_fisik()
            self._tulis("✔ Selesai.\n", "ok")
            self.lbl_status_log.setText(f"✔  {getattr(self, 'judul_proses', 'Proses')} selesai")
            self.lbl_status_log.setStyleSheet(f"color: {ui.warna('SUKSES')}; font-weight: 600;")
        else:
            self._antrean = []
            self._tulis(f"✖ Berhenti dengan kode {kode}. Lihat pesan di atas.\n", "err")
            self._toggle_log(True)
            self.lbl_status_log.setText(f"✖  Gagal (kode {kode})")
            self.lbl_status_log.setStyleSheet(f"color: {ui.warna('BAHAYA')}; font-weight: 600;")
        self._perbarui_log_visibilitas()
        for b_ in (self.b_buka_hasil, getattr(self, "b_buka_hasil2", None)):
            if b_ is not None:
                b_.setEnabled(bool(self.file_terakhir))
        self.cek_ollama()
        log = getattr(self, "log_proses", [])
        try:
            os.makedirs(DATA_APP, exist_ok=True)
            with open(os.path.join(DATA_APP, "log_proses_terakhir.txt"), "w", encoding="utf-8") as f:
                f.write("\n".join([getattr(self, "judul_proses", "")] + log))
        except Exception:  # noqa: BLE001
            pass
        if kode == 0 and self._antrean and self.halaman == "pengawasan":
            args_n, jdl_n, hsl_n, riw_n, meta_n = self._antrean.pop(0)
            self._riwayat = riw_n
            self._meta_proses = meta_n
            self.jalankan(args_n, jdl_n, hsl_n)
            return
        if self.halaman != "fisik":
            self._job_data_fisik = False
            return
        judul = getattr(self, "judul_proses", "Proses")
        job_data, self._job_data_fisik = self._job_data_fisik, False
        if job_data:
            if kode != 0:
                self.muat_data_fisik()
                ui.galat(self, judul, "Gagal. Pesan terakhir:\n\n" + "\n".join(log[-12:]))
            elif hasil and os.path.exists(hasil) and ui.tanya_ya_tidak(
                    self, judul, f"Selesai.\n\nFile Excel:\n{hasil}\n\nBuka file sekarang?"):
                buka(hasil)
            return
        # laporan dibuat dari menu lama (RAB / per laporan): data proyek ikut diperbarui dari file Excel hasil
        fk_baru = self.fisik_data.get("file_kerja") or ""
        if kode == 0 and fk_baru and os.path.exists(fk_baru) and fk_baru.lower().endswith(".xlsx"):
            d = self.kt_fisik.data
            if d is None or not df_perlu_simpan(d) or ui.tanya_ya_tidak(
                    self, "Data Proyek", "Ada perubahan di aplikasi yang belum disimpan ke Excel.\n\n"
                                         "Perbarui data proyek dari file Excel hasil (perubahan aplikasi tertimpa, "
                                         "data lama dicadangkan)?"):
                QTimer.singleShot(300, lambda p_=fk_baru: self.impor_data_fisik(p_))
        if kode == 0 and hasil and os.path.exists(hasil):
            if ui.tanya_ya_tidak(self, judul, f"Selesai.\n\nHasil:\n{hasil}\n\nBuka file sekarang?"):
                buka(hasil)
        elif kode == 0:
            ui.info(self, judul, "Selesai.\n\n" + "\n".join(log[-8:]))
        else:
            ui.galat(self, judul, "Gagal. Pesan terakhir:\n\n" + "\n".join(log[-12:]) +
                     f"\n\nLog lengkap: {os.path.join(DATA_APP, 'log_proses_terakhir.txt')}")

    def _tulis(self, teks, tag=None):
        cur = self.log.textCursor()
        cur.movePosition(QTextCursor.MoveOperation.End)
        fmt = QTextCharFormat()
        warna_tag = {"err": "BAHAYA", "ok": "SUKSES", "info": "AKSEN", "warn": "PERINGATAN"}.get(tag)
        if warna_tag:
            fmt.setForeground(QColor(ui.warna(warna_tag)))
        else:
            fmt.setForeground(QColor(ui.warna("TEKS")))
        cur.insertText(teks, fmt)
        self.log.setTextCursor(cur)
        self.log.ensureCursorVisible()

    def _sibuk(self, ya):
        for b in self.tombol + self.tombol_fisik:
            b.setEnabled(not ya)
        self.b_stop.setEnabled(ya)
        if ya:
            self.pb.setRange(0, 0)
        else:
            self.pb.setRange(0, 100)
            self.pb.setValue(0)

    def hentikan(self):
        self._antrean = []
        if self.proses:
            self.proses.terminate()
            self._tulis("Dihentikan oleh pengguna.\n", "err")
            self.lbl_status_log.setText("●  Dihentikan")
            self.lbl_status_log.setStyleSheet(f"color: {ui.warna('PERINGATAN')}; font-weight: 600;")

    # ------------------------------------------------------------ simpan & tutup
    def _simpan(self):
        self.cfg.update({
            "kontrak": {k: ed.text().strip() for k, ed in self.ed_k.items()},
            "logo": {k: ed.text().strip() for k, ed in self.ed_logo.items()},
            "catatan": self.e_catatan.text().strip(),
            "kendala": [x.strip() for x in self.t_kendala.toPlainText().splitlines() if x.strip()],
            "fisik": getattr(self, "_fisik_awal", ""),
            "output": self.e_output.text().strip(),
            "model": self.cb_model.currentText().strip(),
            "format": self._fmt_val,
        })
        try:
            self._simpan_proyek()
        except Exception as e:  # noqa: BLE001
            print("simpan proyek:", e)
        try:
            self.simpan_fisik()
        except Exception as e:  # noqa: BLE001
            print("simpan proyek fisik:", e)
        simpan_cfg({k: v for k, v in self.cfg.items() if k not in KUNCI_PROYEK and k not in KUNCI_FISIK})

    def closeEvent(self, ev):
        if self.proses and not ui.tanya_ya_tidak(self, "Keluar", "Proses masih berjalan. Hentikan dan keluar?"):
            ev.ignore()
            return
        if self.proses:
            self.proses.terminate()
        if hasattr(self, "pn_mingguan"):
            try:
                self.pn_mingguan.simpan_sekarang()
            except Exception:  # noqa: BLE001
                pass
        if getattr(self, "estimasi", None) is not None:
            try:
                self.estimasi.simpan_sekarang()
            except Exception:  # noqa: BLE001
                pass
        self._simpan()
        ev.accept()


def main():
    app_qt = QApplication.instance() or QApplication(sys.argv)
    win = App()
    win.show()
    win.raise_()
    win.activateWindow()
    return app_qt.exec()


if __name__ == "__main__":
    raise SystemExit(main())
