#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Bangun "Civil AI Workspace.exe" (satu file) dengan PyInstaller.

    pip install pyinstaller openpyxl python-docx python-pptx pillow pymupdf pywin32
    python build_exe.py

Hasil: dist/Civil AI Workspace.exe. Template, logo bawaan, form kontrak & konfigurasi ikut di dalam exe.
Tanda tangan direktur TIDAK dibundel bila tidak ada di src/ (pilih lewat GUI tab Data kontrak & logo).
"""
import os
import sys

import PyInstaller.__main__

AKAR = os.path.dirname(os.path.abspath(__file__))
SEP = os.pathsep  # ';' di Windows, ':' di Linux/Mac


def data(src, dst="."):
    return ["--add-data", f"{os.path.join(AKAR, src)}{SEP}{dst}"]


args = [
    os.path.join(AKAR, "scripts", "app_laporan.py"),
    "--name", "Civil AI Workspace",
    "--onefile", "--windowed", "--noconfirm", "--clean",
    "--paths", os.path.join(AKAR, "scripts"),
    "--distpath", os.path.join(AKAR, "dist"),
    "--workpath", os.path.join(AKAR, "build"),
    "--specpath", os.path.join(AKAR, "build"),
    *data("template", "template"),
    *data("src", "src"),
    *data("DATA KONTRAK PENGAWASAN.txt"),
    *data("konfigurasi_laporan.json"),
    *data("VERSION"),
    "--collect-data", "docx",
    "--collect-data", "pptx",
    "--collect-all", "pymupdf",
    "--hidden-import", "gui_laporan",
    "--hidden-import", "gui.tema",
    "--hidden-import", "gui.komponen",
    "--hidden-import", "gui.dialog_proyek",
    "--hidden-import", "gui.dialog_fisik",
    "--exclude-module", "matplotlib",
    "--exclude-module", "numpy",
    "--exclude-module", "tkinter",
    "--exclude-module", "customtkinter",
    "--exclude-module", "PySide6.QtWebEngineWidgets",
    "--exclude-module", "PySide6.QtWebEngineCore",
    "--exclude-module", "PySide6.QtQuick",
    "--exclude-module", "PySide6.QtQml",
    "--exclude-module", "PySide6.QtMultimedia",
    "--exclude-module", "PySide6.Qt3DCore",
]
if os.path.exists(os.path.join(AKAR, "INFO_BUILD.json")):  # info build (ditulis workflow) untuk pembaruan otomatis
    args += data("INFO_BUILD.json")
if sys.platform.startswith("win"):
    args += ["--hidden-import", "win32com.client", "--hidden-import", "pythoncom", "--hidden-import", "pywintypes",
             "--hidden-import", "win32timezone"]
    ikon = os.path.join(AKAR, "src", "ikon.ico")
    if os.path.exists(ikon):
        args += ["--icon", ikon]

PyInstaller.__main__.run(args)
