"""Bersihkan workbook: hapus nama range rusak/eksternal, link file luar; rumus yang merujuk file luar diganti
nilai tersimpannya (kecuali [n]Database -> Database lokal). Lewat XML supaya grafik/gambar utuh."""
import html
import re
import sys
import zipfile


def bersihkan(src, dst):
    """Kembalikan statistik {'nama', 'rumus_ext', 'db'}."""
    return _bersihkan(src, dst)


def _bersihkan(src, dst):
    zin = zipfile.ZipFile(src)
    out = zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED)
    ext_parts = {n for n in zin.namelist() if n.startswith("xl/externalLinks/")}
    stat = {"nama": 0, "rumus_ext": 0, "db": 0}
    for item in zin.infolist():
        n = item.filename
        if n in ext_parts:
            continue
        data = zin.read(n)
        if n == "xl/workbook.xml":
            t = data.decode("utf-8")
            t = re.sub(r"<externalReferences>.*?</externalReferences>", "", t, flags=re.S)
            def nama(m):
                isi = html.unescape(m.group(2))
                if re.search(r"\[\d+\]|#REF!", isi):
                    stat["nama"] += 1
                    return ""
                return m.group(0)
            t = re.sub(r"(<definedName [^>]*>)(.*?)</definedName>", nama, t, flags=re.S)
            t = re.sub(r"<definedNames>\s*</definedNames>", "", t)
            data = t.encode("utf-8")
        elif n == "xl/_rels/workbook.xml.rels":
            t = data.decode("utf-8")
            t = re.sub(r'<Relationship [^>]*Target="externalLinks/[^"]*"[^>]*/>', "", t)
            data = t.encode("utf-8")
        elif n == "[Content_Types].xml":
            t = data.decode("utf-8")
            t = re.sub(r'<Override [^>]*PartName="/xl/externalLinks/[^"]*"[^>]*/>', "", t)
            data = t.encode("utf-8")
        elif n.startswith("xl/worksheets/sheet") and n.endswith(".xml"):
            t = data.decode("utf-8")
            def sel(m):
                c = m.group(0)
                fm = re.search(r"<f[^>]*>(.*?)</f>", c, flags=re.S)
                if not fm or "[" not in fm.group(1):
                    return c
                f = html.unescape(fm.group(1))
                f2 = re.sub(r"\[\d+\]Database!", "Database!", f)
                f2 = re.sub(r"'\[\d+\]Database'!", "Database!", f2)
                if not re.search(r"\[\d+\]", f2):
                    stat["db"] += 1
                    return c.replace(fm.group(0), fm.group(0).replace(fm.group(1), html.escape(f2, quote=False)))
                stat["rumus_ext"] += 1
                return c.replace(fm.group(0), "")   # sisakan nilai tersimpan <v>
            t = re.sub(r"<c [^>]*>(?:(?!</c>).)*<f[^>]*>(?:(?!</c>).)*</c>", sel, t, flags=re.S)
            data = t.encode("utf-8")
        out.writestr(item, data)
    out.close()
    zin.close()
    return dict(stat, external=len(ext_parts))


if __name__ == "__main__":
    print(bersihkan(sys.argv[1], sys.argv[2]))
