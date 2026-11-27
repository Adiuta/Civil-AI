#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Pemeriksa privasi file bawaan aplikasi (dijalankan di build exe; build gagal bila ada temuan).

Template (Excel/Word), bank pola, konfigurasi & form bawaan TIDAK boleh berisi data kontrak nyata: nama
pekerjaan/paket, dinas, kontraktor, konsultan, nama orang/NIP, nomor/nilai SPK, path folder pengguna, nama
pembuat dokumen. Teks contoh di template memakai penanda [[...]]. Pemeriksa ini memakai POLA UMUM (tanpa daftar
nama asli), jadi aman disimpan di repo.

  python cek_privasi.py            -> periksa folder skill (template/, src/, konfigurasi, form)
"""
import html
import json
import os
import re
import sys
import zipfile

AKAR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

POLA = [
    ("nama badan usaha", re.compile(r"\b(CV|PT|UD|Koperasi)\.?\s+(?!\[\[)[A-Z][A-Za-z]{2,}(?:\s+[A-Z][A-Za-z]+)+")),
    ("NIP", re.compile(r"NIP\.?\s*:?\s*\d{8,}", re.I)),
    ("wilayah bernama", re.compile(r"\b(Kabupaten|Kecamatan|Kelurahan|Desa|Provinsi|Kab\.|Kec\.)\s+(?![/\[(-])"
                                   r"(?!(?:dan|atau|kota|setempat|tempat|lokasi)\b)[A-Za-z]{4,}", re.I)),
    ("instansi bernama", re.compile(r"\b(Dinas|Badan|Bappeda|Bapenda|Diskop\w*|Disdik\w*)\s+(?!/|\[\[|\()"
                                    r"(?!(?:dan|atau|instansi|terkait|teknis)\b)[A-Za-z]{4,}\s+[A-Za-z]{3,}", re.I)),
    ("nomor SPK", re.compile(r"\b\d{3}(?:\.\d+)+/\d+/[A-Za-z]")),
    ("nilai rupiah", re.compile(r"Rp\.?\s?\d{1,3}(?:\.\d{3}){2,}(?:,\d+)?")),
    ("path pengguna", re.compile(r"[A-Za-z]:\\Users\\|x15ac:absPath|/home/[a-z]+/", re.I)),
]
DIIZINKAN = ("Rp 15.000.000",)  # contoh format di form bawaan


def _teks_office(path):
    """(bagian, teks) dari file Office: sel, nilai tersimpan, komentar, teks Word (per paragraf), properti."""
    z = zipfile.ZipFile(path)
    for n in z.namelist():
        if not n.endswith((".xml", ".vml", ".rels")):
            continue
        x = z.read(n).decode("utf-8", "ignore")
        if n == "docProps/core.xml":
            for tag in ("dc:creator", "cp:lastModifiedBy", "dc:title"):
                m = re.search(rf"<{tag}(?: [^>]*)?>([^<]+)</{tag}>", x)
                if m and m.group(1).strip():
                    yield n, f"PROPERTI {tag} = {m.group(1).strip()}"
        if n.startswith("word/") and n.endswith(".xml"):
            for p in re.findall(r"<w:p[ >].*?</w:p>", x, re.S):
                yield n, html.unescape("".join(re.findall(r"<w:t(?: [^>]*)?>([^<]*)</w:t>", p)))
        else:
            for t in re.findall(r">([^<]{3,})<", x):
                yield n, html.unescape(t)
            for t in re.findall(r'(?:absPath|url)="([^"]+)"', x):
                yield n, t


def periksa(akar=AKAR):
    temuan = []
    berkas = []
    for d in ("template", "src"):
        p = os.path.join(akar, d)
        if os.path.isdir(p):
            berkas += [os.path.join(p, f) for f in sorted(os.listdir(p))]
    berkas += [os.path.join(akar, f) for f in ("konfigurasi_laporan.json", "DATA KONTRAK PENGAWASAN.txt")]
    for f in berkas:
        nama = os.path.relpath(f, akar)
        if not os.path.isfile(f):
            continue
        if f.endswith((".xlsx", ".xlsm", ".docx", ".pptx")):
            sumber = _teks_office(f)
        elif f.endswith((".json", ".txt")) and "ahsp" not in os.path.basename(f).lower():
            with open(f, encoding="utf-8") as h:
                sumber = [("", h.read())]
        else:
            continue
        for bagian, teks in sumber:
            if teks.startswith("PROPERTI"):
                temuan.append((nama, bagian, "pembuat/judul dokumen", teks))
                continue
            for jenis, rx in POLA:
                for m in rx.finditer(teks):
                    if m.group(0) in DIIZINKAN:
                        continue
                    temuan.append((nama, bagian, jenis, teks[max(0, m.start() - 30):m.end() + 30]))
    # bank pola: hanya statistik gabungan (tanpa penanda/daftar proyek)
    pb = os.path.join(akar, "template", "bank_pola_jadwal.json")
    if os.path.exists(pb):
        with open(pb, encoding="utf-8") as h:
            b = json.load(h)
        terlarang = {"id", "dibuang", "pekerjaan", "nama", "kontraktor", "konsultan", "lokasi"} & set(b)
        if terlarang:
            temuan.append(("template/bank_pola_jadwal.json", "", "kunci terlarang", ", ".join(sorted(terlarang))))
    return temuan


def main():
    t = periksa()
    for nama, bagian, jenis, cuplik in t:
        print(f"[PRIVASI] {nama} {bagian}: {jenis}: {cuplik!r}")
    if t:
        print(f"\n{len(t)} temuan: file bawaan berisi data kontrak/identitas. Bersihkan dulu (pakai penanda [[...]]).")
        sys.exit(1)
    print("cek privasi: bersih")


if __name__ == "__main__":
    main()
