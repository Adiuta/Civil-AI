#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Pembaruan otomatis "Civil AI Workspace.exe" dari repo rilis publik (kode sumber tetap private).

Workflow build mengunggah ke rilis https://github.com/<REPO_RILIS>/releases/tag/laporan-pengawasan-v<VERSI>:
    Civil.AI.Workspace.exe  ("Civil AI Workspace.exe"; GitHub mengganti spasi nama aset dengan titik)
    LaporanPengawasan.exe   (salinan identik, untuk exe build <= 28 yang masih mengunduh nama lama)
    versi.json   {"versi": "2-beta", "build": 17, "sha": "...", "sha256": "...", "ukuran": 123, "waktu": "...",
                  "catatan": "..."}
Exe membawa file INFO_BUILD.json (json yang sama, tanpa sha256) sehingga tahu nomor build-nya sendiri.

Alur pasang (Windows, .exe):
    unduh ke <exe>.baru -> cek ukuran & sha256 -> ganti nama exe yang sedang jalan jadi <exe>.lama
    (Windows mengizinkan) -> <exe>.baru jadi <exe> -> jalankan exe baru -> app lama keluar.
    Saat start berikutnya <exe>.lama dihapus.
    Exe yang masih bernama LaporanPengawasan.exe mengganti namanya sendiri jadi "Civil AI Workspace.exe"
    saat start (pindah_nama), memperbarui shortcut yang menunjuk ke nama lama, lalu menyegarkan cache ikon.

CLI:  python pembaru.py --cek        (tampilkan build sendiri & build terbaru)
"""
import hashlib
import json
import os
import subprocess
import sys
import urllib.parse
import urllib.request

REPO_RILIS = "Adiuta/civil-ai-rilis"
FROZEN = getattr(sys, "frozen", False)
if FROZEN:
    SKILL_DIR = getattr(sys, "_MEIPASS", os.path.dirname(sys.executable))
else:
    SKILL_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
AGEN = "CivilAIWorkspace-pembaru"
NAMA_EXE = "Civil AI Workspace.exe"
NAMA_LAMA = "LaporanPengawasan.exe"
ASET_EXE = "Civil.AI.Workspace.exe"  # GitHub mengganti spasi di nama aset rilis dengan titik
TANPA_JENDELA = getattr(subprocess, "CREATE_NO_WINDOW", 0)


def _baca(nama):
    try:
        with open(os.path.join(SKILL_DIR, nama), encoding="utf-8-sig") as f:
            return f.read().strip()
    except Exception:  # noqa: BLE001
        return ""


def versi():
    return _baca("VERSION") or "?"


def build_sendiri():
    """Info build yang dibawa exe; kode sumber (bukan exe) = build 0."""
    try:
        d = json.loads(_baca("INFO_BUILD.json") or "{}")
    except ValueError:
        d = {}
    d.setdefault("versi", versi())
    d["build"] = int(d.get("build") or 0)
    return d


def _url(tag, nama):
    if tag == "latest":
        return f"https://github.com/{REPO_RILIS}/releases/latest/download/{urllib.parse.quote(nama)}"
    return f"https://github.com/{REPO_RILIS}/releases/download/{tag}/{urllib.parse.quote(nama)}"


def _ambil_json(url, batas=15):
    req = urllib.request.Request(url, headers={"User-Agent": AGEN, "Cache-Control": "no-cache"})
    with urllib.request.urlopen(req, timeout=batas) as r:
        return json.loads(r.read().decode("utf-8-sig"))


def cek():
    """Kembalikan info rilis yang lebih baru dari exe ini, atau None.

    Dicek: rilis untuk versi yang sama (mis. beta yang diperbarui) dan rilis final terbaru.
    Pembanding = nomor build (nomor run workflow, selalu naik). Error jaringan diteruskan sebagai exception.
    """
    sendiri = build_sendiri()
    calon, galat = [], None
    for tag in (f"laporan-pengawasan-v{sendiri['versi']}", "latest"):
        try:
            d = _ambil_json(_url(tag, "versi.json"))
            d["tag"] = f"laporan-pengawasan-v{d.get('versi')}" if tag == "latest" else tag
            d["build"] = int(d.get("build") or 0)
            calon.append(d)
        except Exception as e:  # noqa: BLE001  (rilis untuk tag ini belum ada, dsb.)
            galat = e
    if not calon:
        if getattr(galat, "code", None) == 404:
            raise RuntimeError(f"belum ada rilis di server update (github.com/{REPO_RILIS}/releases)")
        raise RuntimeError(f"tidak bisa menghubungi server rilis: {galat}")
    terbaru = max(calon, key=lambda d: d["build"])
    return terbaru if terbaru["build"] > sendiri["build"] else None


def bisa_dipasang():
    """Hanya exe Windows yang bisa mengganti dirinya; dari kode sumber cukup git pull."""
    return FROZEN and sys.platform.startswith("win")


def unduh(info, progres=None, berhenti=lambda: False):
    """Unduh exe baru ke <exe>.baru, cek ukuran & sha256. Kembalikan path file baru."""
    tujuan = (sys.executable if FROZEN else os.path.join(os.path.expanduser("~"), NAMA_EXE)) + ".baru"
    req = urllib.request.Request(_url(info["tag"], ASET_EXE), headers={"User-Agent": AGEN})
    h = hashlib.sha256()
    total, didapat = int(info.get("ukuran") or 0), 0
    with urllib.request.urlopen(req, timeout=30) as r, open(tujuan, "wb") as f:
        total = total or int(r.headers.get("Content-Length") or 0)
        while True:
            if berhenti():
                raise RuntimeError("dibatalkan")
            blok = r.read(256 * 1024)
            if not blok:
                break
            f.write(blok)
            h.update(blok)
            didapat += len(blok)
            if progres:
                progres(didapat, total)
    if info.get("ukuran") and didapat != int(info["ukuran"]):
        os.remove(tujuan)
        raise RuntimeError(f"unduhan tidak lengkap ({didapat} dari {info['ukuran']} byte)")
    if info.get("sha256") and h.hexdigest().lower() != str(info["sha256"]).lower():
        os.remove(tujuan)
        raise RuntimeError("file unduhan rusak (sha256 tidak cocok)")
    return tujuan


def pasang(baru):
    """Ganti exe yang sedang jalan dengan file baru lalu jalankan exe baru. Pemanggil harus segera keluar."""
    exe = sys.executable
    lama = exe + ".lama"
    if os.path.exists(lama):
        os.remove(lama)  # sisa pembaruan sebelumnya
    os.replace(exe, lama)  # exe yang sedang jalan boleh diganti nama di Windows
    try:
        os.replace(baru, exe)
    except Exception:
        os.replace(lama, exe)  # kembalikan
        raise
    # exe onefile yang dijalankan dari exe onefile harus mulai bersih (tidak memakai folder sementara induknya)
    env = {k: v for k, v in os.environ.items() if not k.startswith(("_PYI", "_MEI"))}
    env["PYINSTALLER_RESET_ENVIRONMENT"] = "1"
    segarkan_ikon()
    subprocess.Popen([exe], env=env, cwd=os.path.dirname(exe), close_fds=True,
                     creationflags=getattr(subprocess, "DETACHED_PROCESS", 0)
                     | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0))


def segarkan_ikon():
    """Explorer menyimpan cache ikon per path: segarkan supaya ikon exe baru langsung tampil."""
    if not sys.platform.startswith("win"):
        return
    try:
        subprocess.Popen(["ie4uinit.exe", "-show"], creationflags=TANPA_JENDELA)
    except Exception:  # noqa: BLE001
        pass


def _perbarui_shortcut(lama, baru):
    """Arahkan shortcut (.lnk) di Desktop / Start Menu / taskbar yang menunjuk ke exe lama ke exe baru."""
    ps = r"""
$lama = $env:CAW_LAMA; $baru = $env:CAW_BARU
$sh = New-Object -ComObject WScript.Shell
$dirs = @([Environment]::GetFolderPath('Desktop'), [Environment]::GetFolderPath('CommonDesktopDirectory'),
          [Environment]::GetFolderPath('StartMenu'), [Environment]::GetFolderPath('Programs'),
          "$env:APPDATA\Microsoft\Internet Explorer\Quick Launch\User Pinned\TaskBar")
foreach ($d in $dirs) {
  if (-not $d -or -not (Test-Path $d)) { continue }
  Get-ChildItem -Path $d -Filter *.lnk -Recurse -ErrorAction SilentlyContinue | ForEach-Object {
    try {
      $l = $sh.CreateShortcut($_.FullName)
      if ($l.TargetPath -ieq $lama) {
        $l.TargetPath = $baru; $l.IconLocation = "$baru,0"; $l.Save()
        if ($_.BaseName -ieq 'LaporanPengawasan' -or $_.BaseName -ieq 'Civil.AI.Workspace') { Rename-Item $_.FullName 'Civil AI Workspace.lnk' -ErrorAction SilentlyContinue }
      }
    } catch {}
  }
}
"""
    env = dict(os.environ, CAW_LAMA=lama, CAW_BARU=baru)
    try:
        subprocess.Popen(["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", ps],
                         env=env, creationflags=TANPA_JENDELA)
    except Exception:  # noqa: BLE001
        pass


def pindah_nama():
    """Exe bernama lama (LaporanPengawasan.exe, hasil update dari build <= 28) atau nama unduhan rilis
    (Civil.AI.Workspace.exe) mengganti namanya sendiri jadi "Civil AI Workspace.exe". Kembalikan path baru bila diganti, selain itu None."""
    if not bisa_dipasang():
        return None
    exe = sys.executable
    if os.path.basename(exe).lower() not in (NAMA_LAMA.lower(), ASET_EXE.lower()):
        return None
    baru = os.path.join(os.path.dirname(exe), NAMA_EXE)
    try:
        if os.path.exists(baru):
            os.remove(baru)  # sisa salinan lama dengan nama baru
        os.replace(exe, baru)  # exe yang sedang jalan boleh diganti nama di Windows
    except OSError:
        return None  # mis. folder tanpa izin tulis: tetap jalan dengan nama lama
    sys.executable = baru
    _perbarui_shortcut(exe, baru)
    segarkan_ikon()
    return baru


def bersihkan_sisa():
    """Hapus <exe>.lama / <exe>.baru sisa pembaruan (nama baru maupun lama). Aman dipanggil tiap start."""
    if not FROZEN:
        return
    folder = os.path.dirname(sys.executable)
    for nama in {os.path.basename(sys.executable), NAMA_EXE, NAMA_LAMA, ASET_EXE}:
        for akhiran in (".lama", ".baru"):
            p = os.path.join(folder, nama + akhiran)
            try:
                if os.path.exists(p):
                    os.remove(p)
            except OSError:
                pass  # exe lama mungkin belum selesai keluar; dicoba lagi saat start berikutnya


def main():
    s = build_sendiri()
    print(f"Versi {s['versi']}, build {s['build']} {s.get('sha', '')[:7]}")
    try:
        info = cek()
    except Exception as e:  # noqa: BLE001
        raise SystemExit(f"Gagal cek pembaruan: {e}")
    if info:
        print(f"Pembaruan tersedia: versi {info.get('versi')} build {info['build']} ({info.get('waktu', '')})")
        if info.get("catatan"):
            print("  " + info["catatan"])
    else:
        print("Sudah versi terbaru.")


if __name__ == "__main__":
    main()
