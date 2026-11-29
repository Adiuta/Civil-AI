#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Sistem tampilan Civil AI Workspace (CustomTkinter): palet terang/gelap, tipografi, dan komponen berpola ttk
(Frame, Label, Button, Entry, Checkbutton, Radiobutton, Combobox, Spinbox, Progressbar, Scrollbar, LabelFrame =
kartu, Notebook = tab bergaya segmen) supaya kode GUI lama cukup mengganti `ttk.` -> `ui.` tanpa ditulis ulang.
Treeview & Style tetap ttk asli, diberi gaya senada (lihat gaya_ttk).
"""
import tkinter as tk
from tkinter import ttk as _ttk

import customtkinter as ctk

# ----------------------------------------------------------------- palet (terang, gelap)
BG = ("#F4F6FA", "#0F1115")          # latar aplikasi
PANEL = ("#FFFFFF", "#171A21")       # sidebar
KARTU = ("#FFFFFF", "#1C2029")       # kartu
GARIS = ("#E4E7EC", "#2A2F3A")
TEKS = ("#101828", "#E7EAF0")
REDUP = ("#667085", "#98A2B3")
AKSEN = ("#2563EB", "#3B82F6")
AKSEN_HOVER = ("#1D4ED8", "#2563EB")
AKSEN_LEMBUT = ("#EEF4FF", "#1E2A44")
SEKUNDER_HOVER = ("#F2F4F7", "#232836")
SUKSES, PERINGATAN, BAHAYA = ("#12B76A", "#32D583"), ("#F79009", "#FDB022"), ("#F04438", "#F97066")
HURUF = "Segoe UI"


def warna(pasangan):
    """Warna aktif (mode terang/gelap) dari pasangan palet."""
    return pasangan[1] if ctk.get_appearance_mode() == "Dark" else pasangan[0]


def huruf(ukuran=13, tebal=False):
    return ctk.CTkFont(family=HURUF, size=ukuran, weight="bold" if tebal else "normal")


def _px(pt):
    return max(9, round(float(pt) * 1.33))


def _font(f):
    """Font ttk ('Segoe UI', 10, 'bold') -> CTkFont."""
    if f is None or isinstance(f, ctk.CTkFont):
        return f
    if isinstance(f, (tuple, list)):
        nama = f[0] if f else HURUF
        ukuran = _px(f[1]) if len(f) > 1 else 13
        tebal = len(f) > 2 and "bold" in str(f[2])
        return ctk.CTkFont(family=nama, size=ukuran, weight="bold" if tebal else "normal")
    return f


GAYA_LABEL = {"Kecil.TLabel": (11, False, REDUP), "Sub.TLabel": (12, False, REDUP),
              "Judul.TLabel": (20, True, TEKS)}


def _pad(p):
    if not p:
        return 0, 0
    if isinstance(p, (int, float)):
        return int(p), int(p)
    p = list(p)
    return (int(p[0]), int(p[1] if len(p) > 1 else p[0]))


def _sebelum(kw):
    for k in ("before", "after", "in_"):
        if k in kw and hasattr(kw[k], "_luar"):
            kw[k] = kw[k]._luar
    return kw


# ----------------------------------------------------------------- wadah
class Frame(ctk.CTkFrame):
    """Wadah transparan. padding ttk diterapkan sebagai jarak luar (tampak sama karena transparan)."""

    def __init__(self, master=None, padding=0, style=None, **kw):
        kw.setdefault("fg_color", "transparent")
        kw.setdefault("corner_radius", 0)
        kw.pop("relief", None)
        super().__init__(master, **kw)
        self._p = _pad(padding)

    def pack(self, **kw):
        kw.setdefault("padx", self._p[0])
        kw.setdefault("pady", self._p[1])
        return super().pack(**_sebelum(kw))

    def grid(self, **kw):
        kw.setdefault("padx", self._p[0])
        kw.setdefault("pady", self._p[1])
        return super().grid(**kw)


class _Berbungkus(ctk.CTkFrame):
    """Widget isi yang dibungkus bingkai luar (_luar): geometri diteruskan ke bingkai luar."""

    def pack(self, **kw):
        return self._luar.pack(**_sebelum(kw))

    def grid(self, **kw):
        return self._luar.grid(**kw)

    def place(self, **kw):
        return self._luar.place(**kw)

    def pack_forget(self):
        return self._luar.pack_forget()

    def grid_forget(self):
        return self._luar.grid_forget()

    def destroy(self):
        luar = self._luar
        super().destroy()
        try:
            luar.destroy()
        except Exception:  # noqa: BLE001
            pass

    def winfo_ismapped(self):
        return self._luar.winfo_ismapped()


class LabelFrame(_Berbungkus):
    """Kartu membulat dengan judul (pengganti ttk.LabelFrame)."""

    def __init__(self, master=None, text="", padding=8, style=None, **kw):
        self._luar = ctk.CTkFrame(master, fg_color=KARTU, corner_radius=12, border_width=1, border_color=GARIS)
        if text:
            self._judul = ctk.CTkLabel(self._luar, text=text, font=huruf(13, True), text_color=TEKS, anchor="w")
            self._judul.pack(fill="x", padx=14, pady=(10, 0))
        super().__init__(self._luar, fg_color="transparent", corner_radius=0)
        px, py = _pad(padding)
        ctk.CTkFrame.pack(self, fill="both", expand=True, padx=max(px, 12), pady=(4 if text else max(py, 10),
                                                                                  max(py, 10)))

    def configure(self, **kw):
        if "text" in kw and hasattr(self, "_judul"):
            self._judul.configure(text=kw.pop("text"))
        return super().configure(**kw) if kw else None


class Kartu(ctk.CTkFrame):
    """Kartu polos (tanpa judul)."""

    def __init__(self, master=None, **kw):
        kw.setdefault("fg_color", KARTU)
        kw.setdefault("corner_radius", 14)
        kw.setdefault("border_width", 1)
        kw.setdefault("border_color", GARIS)
        super().__init__(master, **kw)


class Notebook(ctk.CTkFrame):
    """Tab bergaya segmen (pengganti ttk.Notebook): add(frame, text=...), select(i)."""

    def __init__(self, master=None, **kw):
        super().__init__(master, fg_color="transparent", corner_radius=0)
        self._seg = ctk.CTkSegmentedButton(self, values=[], command=self._pilih_nama, font=huruf(13, True),
                                           selected_color=AKSEN, selected_hover_color=AKSEN_HOVER,
                                           unselected_color=KARTU, unselected_hover_color=SEKUNDER_HOVER,
                                           fg_color=GARIS, text_color=TEKS, height=34, corner_radius=10)
        ctk.CTkFrame.grid_columnconfigure(self, 0, weight=1)
        self._seg.pack(anchor="w", pady=(0, 10))
        self._tab, self._aktif = [], None

    def add(self, anak, text=""):
        self._tab.append((text, anak))
        self._seg.configure(values=[t for t, _ in self._tab])
        if self._aktif is None:
            self.select(0)

    def _pilih_nama(self, nama):
        i = next((i for i, (t, _) in enumerate(self._tab) if t == nama), 0)
        self.select(i)

    def select(self, i=None):
        if i is None:
            return self._aktif
        if not isinstance(i, int):
            i = next((k for k, (_, a) in enumerate(self._tab) if a is i), 0)
        for _, a in self._tab:
            a.pack_forget()
        teks, anak = self._tab[i]
        anak.pack(fill="both", expand=True)
        self._seg.set(teks)
        self._aktif = i

    def index(self, *_):
        return self._aktif or 0


class Separator(ctk.CTkFrame):
    def __init__(self, master=None, orient="horizontal", **kw):
        super().__init__(master, fg_color=GARIS, corner_radius=0,
                         height=1 if orient == "horizontal" else 10, width=1 if orient != "horizontal" else 10)


# ----------------------------------------------------------------- teks & tombol
class Label(ctk.CTkLabel):
    def __init__(self, master=None, text="", style=None, font=None, foreground=None, wraplength=0, justify="left",
                 width=None, anchor="w", textvariable=None, **kw):
        ukuran, tebal, warna_ = GAYA_LABEL.get(style, (13, False, TEKS))
        kw.pop("background", None)
        kw.pop("padding", None)
        super().__init__(master, text=text, textvariable=textvariable,
                         font=_font(font) or huruf(ukuran, tebal), text_color=foreground or kw.pop("fg", None) or warna_,
                         wraplength=wraplength or 0, justify=justify, anchor=anchor,
                         width=int(width) * 8 if width else 0, **kw)

    def configure(self, **kw):
        if "foreground" in kw:
            kw["text_color"] = kw.pop("foreground")
        if "fg" in kw:
            kw["text_color"] = kw.pop("fg")
        if "font" in kw:
            kw["font"] = _font(kw["font"])
        kw.pop("style", None)
        return super().configure(**kw)

    config = configure


class Button(ctk.CTkButton):
    def __init__(self, master=None, text="", command=None, style=None, state="normal", width=None, **kw):
        utama = style in ("Aksi.TButton", "Utama")
        lebar = int(width) * 9 if width else max(64, len(str(text)) * 8 + 28)
        if utama:
            gaya = dict(fg_color=AKSEN, hover_color=AKSEN_HOVER, text_color=("#FFFFFF", "#FFFFFF"),
                        font=huruf(13, True), height=36)
        else:
            gaya = dict(fg_color="transparent", hover_color=SEKUNDER_HOVER, text_color=TEKS, border_width=1,
                        border_color=GARIS, font=huruf(13), height=34)
        gaya.update(kw)
        super().__init__(master, text=text, command=command, state=state, width=lebar, corner_radius=8, **gaya)

    def configure(self, **kw):
        kw.pop("style", None)
        return super().configure(**kw)

    config = configure


class Entry(ctk.CTkEntry):
    def __init__(self, master=None, textvariable=None, width=None, state="normal", justify="left", show=None, **kw):
        kw.pop("font", None)
        super().__init__(master, textvariable=textvariable, width=int(width) * 8 if width else 200, state=state,
                         justify=justify, height=34, corner_radius=8, border_width=1, border_color=GARIS,
                         fg_color=KARTU, text_color=TEKS, font=huruf(13), **({"show": show} if show else {}))


class Spinbox(Entry):
    def __init__(self, master=None, from_=None, to=None, width=None, textvariable=None, **kw):
        super().__init__(master, textvariable=textvariable, width=width or 6, justify="center")


class Checkbutton(ctk.CTkCheckBox):
    def __init__(self, master=None, text="", variable=None, command=None, state="normal", **kw):
        super().__init__(master, text=text, variable=variable, command=command, state=state, onvalue=True,
                         offvalue=False, font=huruf(13), text_color=TEKS, fg_color=AKSEN, hover_color=AKSEN_HOVER,
                         border_color=REDUP, checkbox_width=20, checkbox_height=20, corner_radius=5,
                         border_width=2)


class Radiobutton(ctk.CTkRadioButton):
    def __init__(self, master=None, text="", value=None, variable=None, command=None, state="normal", **kw):
        super().__init__(master, text=text, value=value, variable=variable, command=command, state=state,
                         font=huruf(13), text_color=TEKS, fg_color=AKSEN, hover_color=AKSEN_HOVER,
                         border_color=REDUP, radiobutton_width=18, radiobutton_height=18, border_width_checked=5,
                         border_width_unchecked=2)


class Combobox(ctk.CTkComboBox):
    def __init__(self, master=None, textvariable=None, values=(), width=None, state="normal", **kw):
        self._cb = []
        super().__init__(master, variable=textvariable, values=[str(v) for v in values],
                         width=int(width) * 9 if width else 180, state=state, height=34, corner_radius=8,
                         border_width=1, border_color=GARIS, button_color=GARIS, button_hover_color=REDUP,
                         fg_color=KARTU, text_color=TEKS, font=huruf(13), dropdown_font=huruf(13),
                         command=lambda v: [f(None) for f in self._cb])

    def bind(self, urutan=None, perintah=None, add=True):
        if urutan == "<<ComboboxSelected>>":
            self._cb.append(perintah)
            return None
        return super().bind(urutan, perintah, add)

    def configure(self, **kw):
        if "values" in kw:
            kw["values"] = [str(v) for v in kw["values"]]
        if "textvariable" in kw:
            kw["variable"] = kw.pop("textvariable")
        return super().configure(**kw)

    config = configure

    def __setitem__(self, k, v):
        self.configure(**{k: v})


class Scrollbar(ctk.CTkScrollbar):
    def __init__(self, master=None, orient="vertical", command=None, **kw):
        super().__init__(master, orientation=orient, command=command, button_color=GARIS,
                         button_hover_color=REDUP, fg_color="transparent", width=12)


class Progressbar(ctk.CTkProgressBar):
    def __init__(self, master=None, mode="indeterminate", length=None, maximum=100, **kw):
        self._mode = mode
        super().__init__(master, mode="determinate", width=length or 200, height=6, corner_radius=3,
                         progress_color=AKSEN, fg_color=GARIS)
        self._maks = maximum or 100
        self.set(0)

    def start(self, *_):  # mode berjalan hanya saat proses aktif (diam = bar kosong)
        if self._mode == "indeterminate":
            super().configure(mode="indeterminate")
        return super().start()

    def stop(self):
        super().stop()
        super().configure(mode="determinate")
        self.set(0)

    def configure(self, **kw):
        if "value" in kw:
            self.set(max(0.0, min(1.0, float(kw.pop("value")) / self._maks)))
        if "maximum" in kw:
            self._maks = kw.pop("maximum")
        return super().configure(**kw) if kw else None

    config = configure


def _campur(hex1, hex2, t):
    a = [int(hex1.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)]
    b = [int(hex2.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)]
    return "#" + "".join(f"{round(x + (y - x) * t):02X}" for x, y in zip(a, b))


# padanan warna baris bertanda untuk mode gelap (kuning = perlu perhatian, hijau = berubah/saran, biru)
GELAP_TANDA = {"#FFF2CC": "#5C4813", "#E2EFDA": "#1E4D30", "#DDEBF7": "#1E3A5F", "#FCE4D6": "#5C2E14"}


class Treeview(_ttk.Treeview):
    """Treeview yang warna baris bertandanya (kuning/hijau/...) menyesuaikan mode terang/gelap: mode gelap =
    warna diredupkan ke latar kartu & teks terang, supaya tetap terbaca."""

    def tag_configure(self, tagname, option=None, **kw):
        if option is None and "background" in kw:
            asli = kw["background"]
            if isinstance(asli, str) and asli.startswith("#") and len(asli) == 7:
                if ctk.get_appearance_mode() == "Dark":
                    kw["background"] = GELAP_TANDA.get(asli.upper(), _campur(warna(KARTU), asli, 0.38))
                    kw.setdefault("foreground", warna(TEKS))
                else:
                    kw.setdefault("foreground", "#101828")
        fg = kw.get("foreground")
        if option is None and ctk.get_appearance_mode() == "Dark" and isinstance(fg, str) and fg.startswith("#") \
                and len(fg) == 7:
            r, g, b = (int(fg[i:i + 2], 16) for i in (1, 3, 5))
            if (0.299 * r + 0.587 * g + 0.114 * b) / 255 < 0.45:  # teks gelap: cerahkan supaya terbaca
                kw["foreground"] = _campur(fg, "#FFFFFF", 0.55)
        return super().tag_configure(tagname, option, **kw)

    tag_config = tag_configure


Style = _ttk.Style


IKON = {"ico": None, "png": None}   # diisi app: path ikon aplikasi (ikon.ico / ikon.png di folder src)


def pasang_ikon(jendela):
    """Ikon aplikasi di judul jendela & taskbar. CustomTkinter memasang ikonnya sendiri ±200 ms setelah jendela
    dibuat, jadi dipasang ulang sesudahnya."""
    def pasang():
        try:
            if IKON["ico"] and jendela.tk.call("tk", "windowingsystem") == "win32":
                jendela.iconbitmap(IKON["ico"])
            elif IKON["png"]:
                foto = tk.PhotoImage(file=IKON["png"])
                jendela.iconphoto(False, foto)
                jendela._foto_ikon = foto
        except Exception:  # noqa: BLE001
            pass
    pasang()
    jendela.after(300, pasang)


class Jendela(ctk.CTkToplevel):
    """Jendela dialog (pengganti tk.Toplevel) dengan latar tema & ikon aplikasi."""

    def __init__(self, master=None, **kw):
        super().__init__(master, fg_color=BG, **kw)
        pasang_ikon(self)
        self.after(150, self._depan)

    def _depan(self):
        try:
            self.lift()
            self.focus_force()
        except Exception:  # noqa: BLE001
            pass

    def grab_set(self):
        try:
            self.wait_visibility()
        except Exception:  # noqa: BLE001
            pass
        try:
            return super().grab_set()
        except tk.TclError:
            return None


def gaya_ttk(root):
    """Gaya Treeview / Scrollbar ttk senada dengan tema aktif (dipanggil ulang saat ganti mode)."""
    st = _ttk.Style(root)
    if "clam" in st.theme_names():
        st.theme_use("clam")
    kartu, teks, garis, redup, aksen = warna(KARTU), warna(TEKS), warna(GARIS), warna(REDUP), warna(AKSEN)
    kepala = warna(("#F8FAFC", "#202533"))
    st.configure("Treeview", background=kartu, fieldbackground=kartu, foreground=teks, rowheight=28,
                 bordercolor=garis, borderwidth=0, font=(HURUF, 10))
    st.configure("Treeview.Heading", background=kepala, foreground=redup, relief="flat", borderwidth=0,
                 font=(HURUF, 10, "bold"), padding=(8, 6))
    st.map("Treeview.Heading", background=[("active", kepala)])
    st.map("Treeview", background=[("selected", aksen)], foreground=[("selected", "#FFFFFF")])
    st.layout("Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
    # daftar besar (mis. dialog Buka proyek): huruf & baris lebih lega
    st.configure("Besar.Treeview", font=(HURUF, 12), rowheight=38)
    st.configure("Besar.Treeview.Heading", font=(HURUF, 11, "bold"), padding=(10, 8))
    st.layout("Besar.Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
    return st
