#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""Dialog proyek, periode laporan, editor foto 4-slot, dan pembaru aplikasi (PySide6)."""
import os
import threading

from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QPixmap
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMenu,
    QProgressBar,
    QScrollArea,
    QStackedWidget,
    QTableWidget,
    QVBoxLayout,
    QWidget,
)

import buat_laporan as bl
import ui


class DialogProyek(QDialog):
    """Daftar proyek pengawasan: buka, buat baru, ganti nama, atau hapus."""

    def __init__(self, app, daftar_fn, ganti_fn, baru_fn, rename_fn, hapus_fn, parent=None):
        super().__init__(parent or app)
        self.app = app
        self._daftar = daftar_fn
        self._ganti = ganti_fn
        self._baru = baru_fn
        self._rename = rename_fn
        self._hapus = hapus_fn
        ui.pasang_ikon(self)
        self.setWindowTitle("Kelola Proyek Pengawasan")
        self.resize(980, 540)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(20, 18, 20, 18)
        lay.setSpacing(12)

        judul = QLabel("Daftar Proyek")
        judul.setObjectName("judul_besar")
        judul.setStyleSheet("font-size: 20px; font-weight: 700;")
        sub = QLabel("Pilih proyek lalu klik Buka (atau klik dua kali). Setiap proyek menyimpan kontrak, file fisik, logo & foto.")
        sub.setObjectName("sub")
        lay.addWidget(judul)
        lay.addWidget(sub)

        k = ui.Kartu()
        kl = QVBoxLayout(k)
        kl.setContentsMargins(14, 14, 14, 14)
        self.tv = QTableWidget()
        ui.atur_tabel(
            self.tv,
            [("nama", "Proyek", 380, "w"), ("file", "File Fisik", 90, "center"),
             ("terakhir", "Laporan Terakhir", 300, "w"), ("diubah", "Diubah", 150, "w")],
            stretch_kol=("nama", "terakhir"),
            baris_tinggi=38,
        )
        self.tv.cellDoubleClicked.connect(lambda *_: self._buka())
        kl.addWidget(self.tv)
        lay.addWidget(k, 1)

        bar = QHBoxLayout()
        bar.setSpacing(8)
        bar.addWidget(ui.buat_tombol("Hapus…", self._aksi_hapus, gaya="bahaya"))
        bar.addWidget(ui.buat_tombol("Ganti Nama…", self._aksi_rename))
        bar.addStretch(1)
        bar.addWidget(ui.buat_tombol("+ Proyek Baru…", self._aksi_baru, gaya="lembut"))
        bar.addWidget(ui.buat_tombol("Buka Proyek", self._buka, gaya="aksi"))
        lay.addLayout(bar)
        self._ids = []
        self._isi()

    def _isi(self):
        self.tv.setRowCount(0)
        self._ids = []
        aktif_id = self.app.cfg.get("proyek_aktif")
        pilih_row = -1
        for i, x in enumerate(self._daftar()):
            self._ids.append(x["id"])
            aktif = x["id"] == aktif_id
            if aktif:
                pilih_row = i
            self.tv.insertRow(i)
            self.tv.setItem(i, 0, ui.item_tabel(("● " if aktif else "") + x["nama"], "w", tebal=aktif))
            self.tv.setItem(i, 1, ui.item_tabel(str(x["n_file"]), "center"))
            self.tv.setItem(i, 2, ui.item_tabel(x["terakhir"] or "—", "w"))
            self.tv.setItem(i, 3, ui.item_tabel(x["diubah"], "w"))
        if pilih_row >= 0:
            self.tv.selectRow(pilih_row)

    def _pid(self):
        r = self.tv.currentRow()
        return self._ids[r] if 0 <= r < len(self._ids) else None

    def _buka(self):
        pid = self._pid()
        if pid and self._ganti(pid):
            self.accept()

    def _aksi_baru(self):
        self.accept()
        self._baru()

    def _aksi_rename(self):
        pid = self._pid()
        if pid and self._rename(pid, parent=self):
            self._isi()

    def _aksi_hapus(self):
        pid = self._pid()
        if pid and self._hapus(pid, parent=self):
            self._isi()


class JendelaFoto(QDialog):
    """Foto dokumentasi per minggu (4 slot sesuai posisi di laporan)."""

    MAKS = 4
    POSISI = {1: "Kiri Atas", 2: "Kanan Atas", 3: "Kiri Bawah", 4: "Kanan Bawah"}

    def __init__(self, app, path, label, minggu_awal=None, saat_ubah=None, parent=None):
        super().__init__(parent or app)
        import jadwal as jd
        self.app = app
        self.path = path
        self.saat_ubah = saat_ubah
        self.base = bl.folder_paket(app.dir_proyek, path)
        self.lama = bl.folder_foto_file(path)
        ui.pasang_ikon(self)
        self.setWindowTitle(f"Foto Dokumentasi — {label}")
        self.resize(1040, 640)

        try:
            self.minggu = jd.baca_mingguan(path)["minggu"]
        except BaseException:  # noqa: BLE001
            self.minggu = []

        lay = QHBoxLayout(self)
        lay.setContentsMargins(18, 18, 18, 18)
        lay.setSpacing(14)

        # Panel kiri: daftar minggu
        kiri = ui.Kartu()
        kiri.setFixedWidth(320)
        lk = QVBoxLayout(kiri)
        lk.setContentsMargins(14, 14, 14, 14)
        lk.setSpacing(8)
        hdr = QLabel("MINGGU")
        hdr.setObjectName("seksi")
        lk.addWidget(hdr)
        self.tv = QTableWidget()
        ui.atur_tabel(self.tv, [("mg", "Mg", 56, "center"), ("periode", "Periode", 170, "w"), ("foto", "Foto", 60, "center")],
                      stretch_kol=("periode",), baris_tinggi=32)
        self.tv.currentCellChanged.connect(lambda *_: self._tampil())
        lk.addWidget(self.tv, 1)
        lay.addWidget(kiri)

        # Panel kanan: 4 slot foto 2x2
        kanan = ui.Kartu()
        ln = QVBoxLayout(kanan)
        ln.setContentsMargins(18, 16, 18, 16)
        ln.setSpacing(6)
        self.lbl = QLabel("Pilih minggu di sebelah kiri.")
        self.lbl.setStyleSheet("font-size: 16px; font-weight: 700;")
        sub = QLabel("Susunan 4 slot foto sesuai layout laporan. Klik kotak untuk memilih atau mengganti foto (tidak disalin).")
        sub.setObjectName("sub")
        sub.setWordWrap(True)
        ln.addWidget(self.lbl)
        ln.addWidget(sub)

        grid_w = QWidget()
        grid_w.setObjectName("transparan")
        self.grid_foto = QGridLayout(grid_w)
        self.grid_foto.setContentsMargins(0, 8, 0, 0)
        self.grid_foto.setSpacing(12)
        ln.addWidget(grid_w, 1)
        lay.addWidget(kanan, 1)

        self._isi(minggu_awal)

    def _berubah(self):
        self.app._simpan()
        self.app._muat_paket()
        if self.saat_ubah:
            self.saat_ubah()

    def _k(self):
        r = self.tv.currentRow()
        if 0 <= r < len(self.minggu):
            return self.minggu[r][0]
        return None

    def _slot(self, k):
        return bl.foto_slot([self.base, self.lama], k)

    def _atur(self, k):
        foto = self.app._gambar_paket(self.path).setdefault("foto", {})
        if str(k) not in foto:
            foto[str(k)] = {str(j): q for j, q in self._slot(k).items()}
        return foto[str(k)]

    def _isi(self, pilih_mg=None):
        target = pilih_mg if pilih_mg is not None else self._k()
        self.tv.blockSignals(True)
        self.tv.setRowCount(0)
        baris_pilih = 0
        for idx, (no, a, b, _) in enumerate(self.minggu):
            per = f"{a:%d/%m} – {b:%d/%m/%Y}" if a and b else ""
            n = len(self._slot(no))
            self.tv.insertRow(idx)
            self.tv.setItem(idx, 0, ui.item_tabel(bl.ROMAWI[no] if no < len(bl.ROMAWI) else no, "center", tebal=True))
            self.tv.setItem(idx, 1, ui.item_tabel(per, "w"))
            self.tv.setItem(idx, 2, ui.item_tabel(f"{n}/4" if n else "—", "center",
                                                  warna_fg=ui.warna("SUKSES" if n else "REDUP")))
            if target == no:
                baris_pilih = idx
        self.tv.blockSignals(False)
        if self.minggu:
            self.tv.selectRow(baris_pilih)
            self._tampil()

    def _tampil(self):
        while self.grid_foto.count():
            item = self.grid_foto.takeAt(0)
            if item.widget():
                item.widget().deleteLater()
        k = self._k()
        if not k:
            return
        slot = self._slot(k)
        rom = bl.ROMAWI[k] if k < len(bl.ROMAWI) else k
        self.lbl.setText(f"Minggu ke-{rom}  ·  {len(slot)} dari 4 foto terisi")
        for i in range(1, self.MAKS + 1):
            kotak = ui.Kartu(lembut=True)
            kl = QVBoxLayout(kotak)
            kl.setContentsMargins(10, 10, 10, 10)
            kl.setSpacing(8)

            p = slot.get(i)
            prev = QLabel()
            prev.setAlignment(Qt.AlignmentFlag.AlignCenter)
            prev.setMinimumSize(270, 175)
            prev.setCursor(Qt.CursorShape.PointingHandCursor)
            prev.setStyleSheet(
                f"background-color: {ui.warna('KARTU')}; border: 1px dashed {ui.warna('GARIS')}; "
                f"border-radius: 10px; color: {ui.warna('REDUP')}; font-size: 12px;"
            )
            ok_img = False
            if p and os.path.exists(p):
                pm = QPixmap(p)
                if not pm.isNull():
                    prev.setPixmap(pm.scaled(290, 180, Qt.AspectRatioMode.KeepAspectRatio,
                                             Qt.TransformationMode.SmoothTransformation))
                    prev.setStyleSheet("background-color: #FFFFFF; border-radius: 10px;")
                    ok_img = True
            if not ok_img:
                prev.setText(f"FOTO {i}\n({self.POSISI[i]})\n\nKlik untuk memilih foto")
            prev.mousePressEvent = lambda ev, s=i: self._pilih_slot(s) if ev.button() == Qt.MouseButton.LeftButton else None
            kl.addWidget(prev, 1)

            bar = QHBoxLayout()
            bar.setSpacing(6)
            nama_f = f"  ·  {os.path.basename(p)[:18]}" if p else ""
            lbl_s = QLabel(f"{i}. {self.POSISI[i]}{nama_f}")
            lbl_s.setStyleSheet("font-size: 12px; font-weight: 600;")
            bar.addWidget(lbl_s, 1)
            bar.addWidget(ui.buat_tombol("Ganti…" if p else "Pilih…", lambda _, s=i: self._pilih_slot(s), gaya="lembut"))
            if p:
                bar.addWidget(ui.buat_tombol("Hapus", lambda _, s=i: self._hapus_slot(s), gaya="bahaya"))
            kl.addLayout(bar)
            self.grid_foto.addWidget(kotak, (i - 1) // 2, (i - 1) % 2)
        self.grid_foto.setColumnStretch(0, 1)
        self.grid_foto.setColumnStretch(1, 1)

    def _pilih_slot(self, i):
        k = self._k()
        if not k:
            return
        rom = bl.ROMAWI[k] if k < len(bl.ROMAWI) else k
        p, _ = QFileDialog.getOpenFileName(
            self, f"Foto {i} ({self.POSISI[i]}) minggu ke-{rom}", "", "Gambar (*.jpg *.jpeg *.png *.bmp)"
        )
        if not p:
            return
        self._atur(k)[str(i)] = os.path.normpath(p)
        self.app._rujukan()
        self._isi(k)
        self._berubah()

    def _hapus_slot(self, i):
        k = self._k()
        if not k:
            return
        rom = bl.ROMAWI[k] if k < len(bl.ROMAWI) else k
        if ui.tanya_ya_tidak(self, self.windowTitle(),
                             f"Lepas foto {i} ({self.POSISI[i]}) dari minggu ke-{rom}?\n(File foto asli tidak dihapus.)"):
            self._atur(k).pop(str(i), None)
            self.app._rujukan()
            self._isi(k)
            self._berubah()


class DialogPeriode(QDialog):
    """Pilih minggu / bulan yang akan dibuat laporannya (beserta status Excel & atur foto)."""

    def __init__(self, app, jenis, daftar, mg_bulan, lanjut, sudah_ada=None, parent=None):
        super().__init__(parent or app)
        self.app = app
        self.jenis = jenis
        self.mg_bulan = mg_bulan
        self.lanjut = lanjut
        self.daftar = daftar
        self.sudah_ada = set(sudah_ada or ())
        ui.pasang_ikon(self)
        nama = "Minggu" if jenis == "mingguan" else "Bulan"
        self.setWindowTitle(f"Pilih {nama} Laporan")
        self.resize(820, min(580, 180 + 46 * len(daftar)))

        lay = QVBoxLayout(self)
        lay.setContentsMargins(20, 18, 20, 18)
        lay.setSpacing(12)

        jdl = QLabel(f"Pilih {nama} yang Dibuat")
        jdl.setStyleSheet("font-size: 19px; font-weight: 700;")
        ket_sambung = (f" Sheet yang dipilih akan ditambahkan/diperbarui ke file Excel proyek yang sama."
                       if self.sudah_ada else "")
        sub = QLabel(f"Centang {nama.lower()} yang akan dibuat; klik Foto… jika dokumentasi perlu diperbarui.{ket_sambung}")
        sub.setObjectName("sub")
        sub.setWordWrap(True)
        lay.addWidget(jdl)
        lay.addWidget(sub)

        kartu = ui.Kartu()
        kl = QVBoxLayout(kartu)
        kl.setContentsMargins(12, 10, 12, 10)
        sc = QScrollArea()
        sc.setWidgetResizable(True)
        sc.setFrameShape(QFrame.Shape.NoFrame)
        sc.viewport().setObjectName("transparan")
        wadah = QWidget()
        wadah.setObjectName("transparan")
        wl = QVBoxLayout(wadah)
        wl.setContentsMargins(4, 4, 4, 4)
        wl.setSpacing(0)

        lalu = {s for s in str(app.cfg.get(f"pilih_{jenis}", "")).split(",") if s}
        default_baru = next((no for no, _ in daftar if no not in self.sudah_ada), daftar[-1][0])
        self._cb = {}
        self._lbl_foto = {}
        for idx, (no, lbl) in enumerate(daftar):
            if idx:
                wl.addWidget(ui.garis("h"))
            row = QWidget()
            row.setObjectName("transparan")
            rl = QHBoxLayout(row)
            rl.setContentsMargins(6, 8, 6, 8)
            rl.setSpacing(10)
            cb = QCheckBox(lbl)
            if self.sudah_ada:
                cb.setChecked(no == default_baru)
            else:
                cb.setChecked((str(no) in lalu) if lalu else (no == daftar[-1][0]))
            self._cb[no] = cb
            rl.addWidget(cb, 1)
            if self.sudah_ada:
                if no in self.sudah_ada:
                    rl.addWidget(ui.Pil("✓ di Excel", "AKSEN_LEMBUT", "AKSEN"))
                else:
                    rl.addWidget(ui.Pil("Belum ada"))
            pil = ui.Pil("...")
            self._lbl_foto[no] = pil
            tb = ui.buat_tombol("Foto…", gaya="lembut")
            tb.clicked.connect(lambda _=False, n=no, b=tb: self._buka_foto(n, b))
            rl.addWidget(pil)
            rl.addWidget(tb)
            wl.addWidget(row)
        wl.addStretch(1)
        sc.setWidget(wadah)
        kl.addWidget(sc)
        lay.addWidget(kartu, 1)

        bb = QHBoxLayout()
        bb.setSpacing(8)
        bb.addWidget(ui.buat_tombol("Semua", lambda: [c.setChecked(True) for c in self._cb.values()]))
        bb.addWidget(ui.buat_tombol("Kosongkan", lambda: [c.setChecked(False) for c in self._cb.values()]))
        bb.addWidget(ui.buat_tombol("Terakhir Saja",
                                    lambda: [c.setChecked(no == daftar[-1][0]) for no, c in self._cb.items()]))
        bb.addStretch(1)
        bb.addWidget(ui.buat_tombol("Batal", self.reject))
        bb.addWidget(ui.buat_tombol("Buat  ›", self._ok, gaya="aksi"))
        lay.addLayout(bb)
        self._hitung_foto()

    def _minggu_dari(self, no):
        return [no] if self.jenis == "mingguan" else sorted(self.mg_bulan.get(no, ()))

    def _hitung_foto(self):
        for no, pil in self._lbl_foto.items():
            try:
                n = sum(
                    len(bl.foto_slot([bl.folder_paket(self.app.dir_proyek, p), bl.folder_foto_file(p)], k))
                    for p in self.app.paket_terpilih() for k in self._minggu_dari(no)
                )
                if n:
                    pil.atur(f"● {n} foto", "SUKSES_LEMBUT", "SUKSES")
                else:
                    pil.atur("● belum ada foto", "BAHAYA_LEMBUT", "BAHAYA")
            except Exception:  # noqa: BLE001
                pass

    def _buka_foto(self, no, tombol):
        mg = self._minggu_dari(no)
        files = [x for x in self.app.paket if x["ada"] and x["path"] in self.app.paket_terpilih()]
        if not files:
            return

        def buka(x):
            dlg = JendelaFoto(self.app, x["path"], x["label"],
                              minggu_awal=mg[0] if mg else None,
                              saat_ubah=self._hitung_foto, parent=self)
            dlg.exec()

        if len(files) == 1:
            buka(files[0])
            return
        menu = QMenu(self)
        for x in files:
            act = menu.addAction(x["label"] or os.path.basename(x["path"]))
            act.triggered.connect(lambda _=False, x=x: buka(x))
        menu.exec(tombol.mapToGlobal(tombol.rect().bottomLeft()))

    def _ok(self):
        pilih = [str(no) for no, cb in self._cb.items() if cb.isChecked()]
        if not pilih:
            ui.galat(self, "Periode", f"Centang minimal satu {'minggu' if self.jenis == 'mingguan' else 'bulan'}.")
            return
        self.app.cfg[f"pilih_{self.jenis}"] = ",".join(pilih)
        self.accept()
        self.lanjut(",".join(pilih))


class JendelaUpdate(QDialog):
    """Unduh exe baru dengan progres halus lalu pasang & buka ulang aplikasi."""

    _sig_prog = Signal(int, int)
    _sig_pasang = Signal(str)
    _sig_gagal = Signal(str)

    def __init__(self, app, info):
        super().__init__(app)
        self.app = app
        self.info = info
        self.batal = False
        ui.pasang_ikon(self)
        self.setWindowTitle("Update Aplikasi")
        self.setFixedWidth(440)
        self.setModal(True)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(20, 18, 20, 18)
        lay.setSpacing(10)
        jdl = QLabel(f"Mengunduh versi {info.get('versi')} (build {info['build']})…")
        jdl.setStyleSheet("font-size: 14px; font-weight: 700;")
        lay.addWidget(jdl)
        self.pb = QProgressBar()
        self.pb.setRange(0, 100)
        self.pb.setTextVisible(False)
        lay.addWidget(self.pb)
        self.l = QLabel("Menyiapkan unduhan…")
        self.l.setObjectName("kecil")
        lay.addWidget(self.l)
        bb = QHBoxLayout()
        bb.addStretch(1)
        bb.addWidget(ui.buat_tombol("Batal", self._batal))
        lay.addLayout(bb)

        self._sig_prog.connect(self._on_prog)
        self._sig_pasang.connect(self._on_pasang)
        self._sig_gagal.connect(self._on_gagal)
        threading.Thread(target=self._kerja, daemon=True).start()

    def closeEvent(self, ev):
        self.batal = True
        super().closeEvent(ev)

    def _batal(self):
        self.batal = True
        self.reject()

    def _on_prog(self, n, total):
        if total:
            self.pb.setValue(int(n * 100 / total))
        self.l.setText(f"{n / 1048576:.1f} MB" + (f" dari {total / 1048576:.1f} MB" if total else ""))

    def _kerja(self):
        import pembaru
        try:
            baru = pembaru.unduh(self.info, lambda n, t: self._sig_prog.emit(n, t), lambda: self.batal)
            self._sig_pasang.emit(baru)
        except Exception as e:  # noqa: BLE001
            self._sig_gagal.emit(str(e))

    def _on_gagal(self, e):
        self.reject()
        if e != "dibatalkan":
            import pembaru
            ui.galat(self.app, "Update", f"Update gagal:\n{e}\n\nCoba lagi nanti, atau download manual dari "
                     f"github.com/{pembaru.REPO_RILIS}/releases")

    def _on_pasang(self, baru):
        import pembaru
        self.l.setText("Memasang & membuka ulang aplikasi…")
        try:
            pembaru.pasang(baru)
        except Exception as e:  # noqa: BLE001
            self.reject()
            ui.galat(self.app, "Update", f"Tidak bisa mengganti file aplikasi:\n{e}\n\nFile baru tersimpan di:\n"
                     f"{baru}\nTutup aplikasi lalu ganti 'Civil AI Workspace.exe' dengan file itu "
                     "(hapus akhiran .baru).")
            return
        self.app._simpan()
        self.accept()
        os._exit(0)


class DialogSetupPengawasan(QDialog):
    """Wizard 3 langkah saat membuat/memilih proyek Pengawasan:
    1. Nama & Folder Simpan -> 2. File Referensi (Laporan Fisik) -> 3. Data Kontrak."""

    def __init__(self, app, field_kontrak, awal=None, salin_sumber=None, mode_baru=False, parent=None):
        super().__init__(parent or app)
        self.app = app
        self._field_kontrak = field_kontrak
        self._salin_sumber = salin_sumber
        self._mode_baru = mode_baru
        self.hasil = None
        awal = dict(awal or {})

        ui.pasang_ikon(self)
        self.setWindowTitle("Buat Proyek Pengawasan Baru" if mode_baru else "Setup Proyek Pengawasan")
        self.resize(820, 620)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(20, 18, 20, 18)
        lay.setSpacing(12)

        jdl = QLabel("Setup Proyek Pengawasan" if not mode_baru else "Buat Proyek Pengawasan Baru")
        jdl.setStyleSheet("font-size: 19px; font-weight: 700;")
        sub = QLabel("Lengkapi lokasi penyimpanan, file referensi laporan fisik, dan data kontrak konsultan.")
        sub.setObjectName("sub")
        lay.addWidget(jdl)
        lay.addWidget(sub)

        # Indikator langkah 1 -> 2 -> 3
        ind = QHBoxLayout()
        ind.setSpacing(8)
        self._pils = []
        for idx, nm in enumerate(("1. Lokasi Simpan", "2. File Laporan Fisik", "3. Data Kontrak"), 1):
            p = ui.Pil(nm)
            self._pils.append(p)
            ind.addWidget(p)
            if idx < 3:
                ar = QLabel("›")
                ar.setObjectName("sub")
                ind.addWidget(ar)
        ind.addStretch(1)
        lay.addLayout(ind)

        self.stack = QStackedWidget()
        lay.addWidget(self.stack, 1)

        # ---- Langkah 1: Nama & Folder Simpan
        h1 = ui.Kartu()
        l1 = QVBoxLayout(h1)
        l1.setContentsMargins(20, 18, 20, 18)
        l1.setSpacing(12)

        l_nm = QLabel("Nama Proyek")
        l_nm.setStyleSheet("font-weight: 600;")
        self.e_nama = QLineEdit(awal.get("nama", ""))
        self.e_nama.setPlaceholderText("Mis. Pengawasan Pembangunan Gedung SDN 1…")
        l1.addWidget(l_nm)
        l1.addWidget(self.e_nama)

        l_out = QLabel("Dimana file laporan akan disimpan?")
        l_out.setStyleSheet("font-weight: 600; margin-top: 4px;")
        ro = QHBoxLayout()
        ro.setSpacing(8)
        self.e_output = QLineEdit(awal.get("output", ""))
        self.e_output.setPlaceholderText("Kosongkan = folder 'LAPORAN PENGAWASAN' di sebelah file laporan fisik")
        ro.addWidget(self.e_output, 1)
        ro.addWidget(ui.buat_tombol("Pilih Folder…", self._pilih_output, gaya="lembut"))
        l1.addWidget(l_out)
        l1.addLayout(ro)

        ket_out = QLabel("Mingguan & Bulanan menyambung sheet di 1 file Excel (kecuali PDF Saja). Kosongkan = folder 'LAPORAN PENGAWASAN' di sebelah file fisik.")
        ket_out.setObjectName("kecil")
        ket_out.setWordWrap(True)
        l1.addWidget(ket_out)

        l1.addWidget(ui.garis("h"))
        rf = QHBoxLayout()
        lf = QLabel("Format Dokumen")
        lf.setStyleSheet("font-weight: 600;")
        self._peta_fmt = ("excel", "excel_pdf", "pdf")
        fmt_awal = awal.get("format", "excel_pdf")
        if fmt_awal not in self._peta_fmt:
            fmt_awal = "excel_pdf"
        self._fmt_val = fmt_awal
        self._seg_fmt = ui.SegmenPilihan(["Excel/Word", "Excel/Word + PDF", "PDF Saja"],
                                         aktif=self._peta_fmt.index(fmt_awal))
        self._seg_fmt.berubah.connect(lambda i, _: setattr(self, "_fmt_val", self._peta_fmt[i]))
        rf.addWidget(lf)
        rf.addStretch(1)
        rf.addWidget(self._seg_fmt)
        l1.addLayout(rf)

        l1.addWidget(ui.garis("h"))
        ra = QHBoxLayout()
        ra.setSpacing(8)
        la = QLabel("AI Lokal (Narasi PPT)")
        la.setStyleSheet("font-weight: 600;")
        self.cb_model = QComboBox()
        self.cb_model.setEditable(True)
        daftar_m = []
        if hasattr(app, "cb_model"):
            daftar_m = [app.cb_model.itemText(i) for i in range(app.cb_model.count())]
        if not daftar_m:
            daftar_m = ["Tanpa AI (kalimat baku)", "qwen3:4b-instruct", "qwen3:8b", "qwen3:4b"]
        self.cb_model.addItems(daftar_m)
        m_awal = awal.get("model") or (app.cb_model.currentText() if hasattr(app, "cb_model") else daftar_m[0])
        self.cb_model.setCurrentText(m_awal)
        ra.addWidget(la)
        ra.addWidget(self.cb_model, 1)
        l1.addLayout(ra)
        k_ai = QLabel("Opsional untuk narasi slide PPT. Bisa diubah kapan saja di tab Data & Pengaturan Proyek.")
        k_ai.setObjectName("kecil")
        l1.addWidget(k_ai)

        if mode_baru and salin_sumber:
            l1.addWidget(ui.garis("h"))
            self.cb_salin = QCheckBox("Salin data kontrak pengawasan, logo & tanda tangan dari proyek sebelumnya")
            self.cb_salin.setChecked(True)
            self.cb_salin.toggled.connect(self._terapkan_salinan)
            l1.addWidget(self.cb_salin)
        else:
            self.cb_salin = None
        l1.addStretch(1)
        self.stack.addWidget(h1)

        # ---- Langkah 2: File Referensi (Laporan Fisik)
        h2 = ui.Kartu()
        l2 = QVBoxLayout(h2)
        l2.setContentsMargins(20, 18, 20, 18)
        l2.setSpacing(10)

        l_ref = QLabel("File Referensi Laporan Fisik (.xlsx / .xlsm)")
        l_ref.setStyleSheet("font-weight: 600;")
        l2.addWidget(l_ref)
        ket_ref = QLabel("Pilih file Laporan Fisik dari kontraktor yang sudah berisi jadwal TS & sheet Mingguan.")
        ket_ref.setObjectName("kecil")
        l2.addWidget(ket_ref)

        tb2 = QHBoxLayout()
        self._mode_paket = awal.get("mode_paket", "satu")
        self._seg_mode = ui.SegmenPilihan(["Satu Paket", "Gabungan"],
                                          aktif=(0 if self._mode_paket == "satu" else 1))
        self._seg_mode.berubah.connect(lambda i, _: self._ganti_mode("satu" if i == 0 else "banyak"))
        tb2.addWidget(self._seg_mode)
        tb2.addStretch(1)
        tb2.addWidget(ui.buat_tombol("Segarkan", self._isi_tabel_file))
        tb2.addWidget(ui.buat_tombol("Hapus", self._hapus_file, gaya="bahaya"))
        tb2.addWidget(ui.buat_tombol("+ Tambah File", self._tambah_file, gaya="aksi"))
        l2.addLayout(tb2)

        self._files = [dict(x) for x in (awal.get("fisik_file") or [])]
        self.tv_file = QTableWidget()
        ui.atur_tabel(self.tv_file, [
            ("pilih", "Pilih", 48, "center"),
            ("nama", "Paket / Pekerjaan", 230, "w"),
            ("file", "File Excel", 170, "w"),
            ("minggu", "Realisasi", 92, "center"),
            ("path", "Lokasi File", 220, "w"),
        ], stretch_kol=("nama", "path"), baris_tinggi=30)
        self.tv_file.cellClicked.connect(self._klik_file)
        l2.addWidget(self.tv_file, 1)
        self.lbl_file_info = QLabel("")
        self.lbl_file_info.setObjectName("kecil")
        l2.addWidget(self.lbl_file_info)
        self.stack.addWidget(h2)

        # ---- Langkah 3: Data Kontrak Konsultan Pengawas
        h3 = ui.Kartu()
        l3 = QVBoxLayout(h3)
        l3.setContentsMargins(20, 18, 20, 18)
        l3.setSpacing(10)

        bk = QHBoxLayout()
        lk3 = QLabel("Data Kontrak Konsultan Pengawas")
        lk3.setStyleSheet("font-weight: 600;")
        bk.addWidget(lk3, 1)
        bk.addWidget(ui.buat_tombol("Impor dari Word / Excel / txt…", self._impor_kontrak, gaya="lembut"))
        l3.addLayout(bk)

        sc3 = QScrollArea()
        sc3.setWidgetResizable(True)
        sc3.setFrameShape(QFrame.Shape.NoFrame)
        sc3.viewport().setObjectName("transparan")
        w3 = QWidget()
        w3.setObjectName("transparan")
        gk = QGridLayout(w3)
        gk.setContentsMargins(0, 0, 4, 0)
        gk.setSpacing(10)
        self.ed_k = {}
        kontrak_awal = dict(awal.get("kontrak") or {})
        tengah = (len(field_kontrak) + 1) // 2
        for idx, (lbl, key, ket) in enumerate(field_kontrak):
            kol = 0 if idx < tengah else 1
            baris = idx if idx < tengah else idx - tengah
            sel = QVBoxLayout()
            sel.setSpacing(2)
            lb_w = QLabel(lbl)
            lb_w.setStyleSheet("font-size: 12px; font-weight: 600;")
            ed = QLineEdit(str(kontrak_awal.get(key, "") or ""))
            if ket:
                ed.setPlaceholderText(ket)
            self.ed_k[key] = ed
            sel.addWidget(lb_w)
            sel.addWidget(ed)
            gk.addLayout(sel, baris, kol)
        gk.setColumnStretch(0, 1)
        gk.setColumnStretch(1, 1)
        sc3.setWidget(w3)
        l3.addWidget(sc3, 1)
        self.stack.addWidget(h3)

        # ---- Tombol navigasi bawah
        bb = QHBoxLayout()
        bb.setSpacing(8)
        bb.addWidget(ui.buat_tombol("Batal", self.reject))
        if not mode_baru and self._files:
            bb.addWidget(ui.buat_tombol("Langsung Buka Pekerjaan  ›", self._simpan_tutup, gaya="lembut"))
        bb.addStretch(1)
        self.b_prev = ui.buat_tombol("‹ Sebelumnya", self._prev)
        self.b_next = ui.buat_tombol("Lanjut  ›", self._next, gaya="aksi")
        bb.addWidget(self.b_prev)
        bb.addWidget(self.b_next)
        lay.addLayout(bb)

        self._isi_tabel_file()
        if mode_baru and salin_sumber:
            self._terapkan_salinan(True)
        self._ke_langkah(0)

    def _ke_langkah(self, idx):
        idx = max(0, min(2, idx))
        self.stack.setCurrentIndex(idx)
        for i, p in enumerate(self._pils):
            if i == idx:
                p.atur(p.text(), "AKSEN_LEMBUT", "AKSEN")
            elif i < idx:
                p.atur(p.text(), "SUKSES_LEMBUT", "SUKSES")
            else:
                p.atur(p.text(), "KARTU_2", "REDUP")
        self.b_prev.setEnabled(idx > 0)
        self.b_next.setText("Simpan & Buka Pekerjaan  ›" if idx == 2 else "Lanjut  ›")

    def _terapkan_salinan(self, ya):
        if not self._salin_sumber:
            return
        k_salin = (self._salin_sumber.get("kontrak") or {}) if ya else {}
        for key, ed in self.ed_k.items():
            if ya and key in k_salin:
                ed.setText(str(k_salin[key] or ""))
            elif not ya:
                ed.clear()

    def _pilih_output(self):
        d = QFileDialog.getExistingDirectory(self, "Pilih folder simpan hasil laporan", self.e_output.text().strip() or "")
        if d:
            self.e_output.setText(os.path.normpath(d))

    def _tambah_file(self):
        awal = self._files[-1]["path"] if self._files else os.path.expanduser("~")
        awal = awal if os.path.isdir(awal) else os.path.dirname(awal)
        pilih, _ = QFileDialog.getOpenFileNames(
            self, "Pilih file laporan fisik Excel", awal if os.path.isdir(awal) else "", "Excel (*.xlsx *.xlsm)")
        ada = {os.path.normcase(x["path"]) for x in self._files if x.get("path")}
        salah = []
        for p in pilih:
            p = os.path.normpath(p)
            if os.path.normcase(p) in ada:
                continue
            if not bl.adalah_laporan_fisik(p):
                salah.append(os.path.basename(p))
                continue
            if self._mode_paket == "satu":
                for x in self._files:
                    x["dipilih"] = False
            self._files.append({"path": p, "dipilih": True})
            if not self.e_nama.text().strip():
                self.e_nama.setText(bl._label_file(p))
        if salah:
            ui.peringatan(self, "Bukan Laporan Fisik",
                          "File tidak memiliki sheet Laporan Mingguan:\n\n" + "\n".join(salah))
        self._isi_tabel_file()
        self._lengkapi_dari_fisik()

    def _ganti_mode(self, mode):
        self._mode_paket = mode
        if mode == "satu":
            ketemu = False
            for x in self._files:
                if x.get("dipilih", True) and not ketemu:
                    ketemu = True
                elif ketemu:
                    x["dipilih"] = False
        self._isi_tabel_file()

    def _klik_file(self, row, col):
        if col != 0 or not (0 <= row < len(self._files)):
            return
        cur = not bool(self._files[row].get("dipilih", True))
        if cur and self._mode_paket == "satu":
            for i, x in enumerate(self._files):
                x["dipilih"] = (i == row)
        else:
            self._files[row]["dipilih"] = cur
        self._isi_tabel_file()

    def _hapus_file(self):
        r = self.tv_file.currentRow()
        if 0 <= r < len(self._files):
            del self._files[r]
            self._isi_tabel_file()

    def _isi_tabel_file(self):
        self.tv_file.setRowCount(0)
        for i, x in enumerate(self._files):
            p = x["path"]
            ada = os.path.exists(p)
            n_real = "—"
            if ada:
                try:
                    import laporan_fisik as lf
                    n_real = f"{len(lf.minggu_tersedia(p))} minggu"
                except Exception:  # noqa: BLE001
                    pass
            dipilih = bool(x.get("dipilih", True))
            self.tv_file.insertRow(i)
            self.tv_file.setItem(i, 0, ui.item_tabel("☑" if dipilih else "☐", "center"))
            self.tv_file.setItem(i, 1, ui.item_tabel(bl._label_file(p) if ada else os.path.basename(p), "w"))
            self.tv_file.setItem(i, 2, ui.item_tabel(os.path.basename(p) if ada else "⚠ tidak ada", "w"))
            self.tv_file.setItem(i, 3, ui.item_tabel(n_real if ada else "Tidak ada", "center"))
            self.tv_file.setItem(i, 4, ui.item_tabel(p, "w"))
        if not self._files:
            self.lbl_file_info.setText("Belum ada file referensi dipilih.")
        else:
            n_sel = sum(1 for x in self._files if x.get("dipilih", True))
            self.lbl_file_info.setText(
                f"{n_sel} dari {len(self._files)} file dipilih. Foto & ilustrasi per paket dapat diatur di tab Data & Pengaturan Proyek."
            )

    def _lengkapi_dari_fisik(self):
        for x in self._files:
            p = x.get("path", "")
            if not os.path.exists(p):
                continue
            try:
                import jadwal as jd
                info = jd.data_database(p)
                for src_k, dst_k in (("pekerjaan", "pekerjaan"), ("lokasi", "lokasi"),
                                     ("tahun", "tahun"), ("konsultan", "konsultan")):
                    if info.get(src_k) and not self.ed_k[dst_k].text().strip():
                        self.ed_k[dst_k].setText(str(info[src_k]))
            except Exception:  # noqa: BLE001
                pass
            break

    def _impor_kontrak(self):
        p, _ = QFileDialog.getOpenFileName(
            self, "Pilih dokumen data kontrak (Word / Excel / teks)", "",
            "Data kontrak (*.docx *.xlsx *.xlsm *.txt);;Word (*.docx);;Excel (*.xlsx *.xlsm);;Teks (*.txt)",
        )
        if not p:
            return
        k = self.app._baca_form(p)
        if not k:
            ui.peringatan(self, "Impor", "Tidak ada isian kontrak yang dikenali di file itu.")
            return
        for key, ed in self.ed_k.items():
            if key in k:
                ed.setText(k[key])

    def _prev(self):
        self._ke_langkah(self.stack.currentIndex() - 1)

    def _next(self):
        idx = self.stack.currentIndex()
        if idx == 0:
            if not " ".join(self.e_nama.text().split()):
                ui.peringatan(self, "Nama Proyek", "Isi nama proyek terlebih dahulu.")
                self.e_nama.setFocus()
                return
            self._ke_langkah(1)
        elif idx == 1:
            self._lengkapi_dari_fisik()
            self._ke_langkah(2)
        else:
            self._simpan_tutup()

    def _simpan_tutup(self):
        tgl = self.ed_k["tgl_spk"].text().strip()
        if tgl and bl.parse_tgl(tgl) is None:
            ui.galat(self, "Tanggal SPK", f"Tanggal SPK tidak dikenali: '{tgl}'.\nContoh: 05 Juni 2026")
            return
        nama = " ".join(self.e_nama.text().split()) or "Proyek Pengawasan"
        self.hasil = {
            "nama": nama,
            "output": self.e_output.text().strip(),
            "format": self._fmt_val,
            "model": self.cb_model.currentText().strip(),
            "mode_paket": self._mode_paket,
            "fisik_file": [dict(x, dipilih=bool(x.get("dipilih", True))) for x in self._files],
            "kontrak": {k: ed.text().strip() for k, ed in self.ed_k.items()},
            "salin": bool(self.cb_salin and self.cb_salin.isChecked()),
        }
        self.accept()
