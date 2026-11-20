#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Penghubung ke AI lokal (Ollama atau LM Studio) untuk menulis NARASI saja.

Prinsip:
- Angka (progres, rencana, deviasi, bobot) SELALU dihitung oleh script, bukan oleh AI.
- AI hanya merangkai kalimat dari fakta yang diberikan.
- Setiap angka di jawaban AI diperiksa. Jika AI menulis angka yang tidak ada di fakta,
  jawaban dibuang dan dipakai kalimat baku (fallback). Begitu juga jika AI tidak bisa dihubungi.

Tanpa library tambahan (hanya urllib bawaan Python).

Contoh:
    from ai_lokal import AI
    ai = AI("ollama", "qwen3:4b-instruct")
    teks, sumber = ai.narasi(fakta, kalimat_baku, angka_boleh)
"""
import json
import re
import urllib.error
import urllib.request

URL_DEFAULT = {
    "ollama": "http://localhost:11434",
    "lmstudio": "http://localhost:1234",
}

SISTEM = (
    "Anda adalah konsultan pengawas konstruksi di Indonesia yang menulis laporan resmi "
    "untuk Pemberi Tugas (dinas pemerintah). Tulis dalam Bahasa Indonesia baku, kalimat "
    "formal, ringkas, tanpa poin-poin, tanpa judul, tanpa markdown. "
    "ATURAN WAJIB: gunakan HANYA angka yang ada di FAKTA, tulis persis sama; jangan "
    "menambah angka, tanggal, nama, atau penilaian mutu yang tidak ada di FAKTA. "
    "Jangan menebak penyebab (mis. efisiensi, komitmen tim, cuaca), jangan memuji, dan "
    "jangan menambah saran atau peringatan yang tidak tertulis di FAKTA. Cukup sampaikan "
    "kondisi progres apa adanya."
)

RE_ANGKA = re.compile(r"\d+(?:[.,]\d+)*")
RE_THINK = re.compile(r"<think>.*?</think>", re.S)


def _norm_angka(s):
    """'38,871' / '38.871' / '38.8710' -> '38.871'; '100,000' -> '100'."""
    s = s.replace(",", ".")
    if s.count(".") > 1:  # pemisah ribuan: 99.575.000
        s = s.replace(".", "")
    try:
        f = float(s)
    except ValueError:
        return s
    return ("%.3f" % f).rstrip("0").rstrip(".")


class AI:
    def __init__(self, mesin="tanpa", model="", url="", timeout=180):
        self.mesin = (mesin or "tanpa").lower()
        self.model = model
        self.url = (url or URL_DEFAULT.get(self.mesin, "")).rstrip("/")
        self.timeout = timeout
        self.catatan = []  # pesan untuk pengguna (AI mati, angka ditolak, dll.)
        self._mati = False

    @property
    def aktif(self):
        return self.mesin in URL_DEFAULT and not self._mati

    # ------------------------------------------------------------ panggilan HTTP
    def _post(self, path, data):
        req = urllib.request.Request(self.url + path, json.dumps(data).encode("utf-8"),
                                     {"Content-Type": "application/json"})
        with urllib.request.urlopen(req, timeout=self.timeout) as r:
            return json.loads(r.read().decode("utf-8"))

    def siap(self, timeout=5):
        """Cek cepat: server AI hidup dan model ada. Kembalikan (bool, pesan)."""
        try:
            if self.mesin == "ollama":
                with urllib.request.urlopen(self.url + "/api/tags", timeout=timeout) as r:
                    ada = [m["name"] for m in json.loads(r.read())["models"]]
            else:
                with urllib.request.urlopen(self.url + "/v1/models", timeout=timeout) as r:
                    ada = [m["id"] for m in json.loads(r.read())["data"]]
        except Exception as e:
            self._mati = True
            return False, f"AI lokal tidak bisa dihubungi ({self.url}): {e}"
        if self.model and self.model not in ada and f"{self.model}:latest" not in ada:
            self._mati = True
            return False, f"Model '{self.model}' belum diunduh (ollama pull {self.model})"
        return True, "ok"

    def tanya(self, prompt, sistem=None):
        pesan = [{"role": "system", "content": sistem or SISTEM}, {"role": "user", "content": prompt}]
        if self.mesin == "ollama":
            j = self._post("/api/chat", {"model": self.model, "messages": pesan, "stream": False,
                                         "think": False, "options": {"temperature": 0.3}})
            teks = j.get("message", {}).get("content", "")
        else:  # LM Studio / server lain yang kompatibel OpenAI
            j = self._post("/v1/chat/completions", {"model": self.model, "messages": pesan,
                                                    "temperature": 0.3})
            teks = j["choices"][0]["message"]["content"]
        teks = RE_THINK.sub("", teks).strip()
        if "</think>" in teks:  # model "thinking" yang tidak mengirim tag pembuka
            teks = teks.split("</think>")[-1].strip()
        teks = re.sub(r"[*#`]+", "", teks)  # buang sisa markdown
        return re.sub(r"\s+", " ", teks).strip()

    # ------------------------------------------------------------ narasi aman
    def narasi(self, fakta, kalimat_baku, angka_boleh, instruksi="", maks_kalimat=4):
        """Kembalikan (teks, sumber). sumber = 'ai' atau 'baku'."""
        if not self.aktif:
            return kalimat_baku, "baku"
        prompt = (
            "FAKTA:\n" + "\n".join("- " + f for f in fakta) +
            f"\n\nTUGAS: {instruksi or 'Tulis paragraf narasi laporan berdasarkan FAKTA di atas.'} "
            f"Maksimal {maks_kalimat} kalimat. Jangan mengulang daftar fakta mentah-mentah."
        )
        try:
            teks = self.tanya(prompt)
        except (urllib.error.URLError, OSError, KeyError, ValueError) as e:
            self._mati = True
            self.catatan.append(f"AI lokal ({self.mesin} {self.url}) tidak bisa dihubungi: {e}. "
                                "Narasi memakai kalimat baku.")
            return kalimat_baku, "baku"
        if not teks:
            return kalimat_baku, "baku"
        boleh = {_norm_angka(a) for a in angka_boleh}
        for f in list(fakta) + [instruksi]:
            boleh |= {_norm_angka(a) for a in RE_ANGKA.findall(f)}
        asing = [a for a in RE_ANGKA.findall(teks) if _norm_angka(a) not in boleh]
        if asing:
            self.catatan.append(f"Narasi AI ditolak karena memuat angka di luar data ({', '.join(asing[:5])}); "
                                "dipakai kalimat baku.")
            return kalimat_baku, "baku"
        return seragamkan_angka(teks, list(fakta) + list(angka_boleh)), "ai"


def seragamkan_angka(teks, sumber):
    """Tulis ulang angka di jawaban AI persis seperti di data (mis. AI menulis 41.784%,
    data 41,784% -> jadi 41,784%), supaya format desimal sama dengan bagian laporan lain."""
    bentuk = {}
    for s in sumber:
        for a in RE_ANGKA.findall(str(s)):
            n = _norm_angka(a)
            if n not in bentuk or ("," in a and "," not in bentuk[n]):
                bentuk[n] = a
    return RE_ANGKA.sub(lambda m: bentuk.get(_norm_angka(m.group(0)), m.group(0)), teks)


def cek(mesin="ollama", model="", url=""):
    """Tes koneksi: python ai_lokal.py ollama qwen3:4b-instruct"""
    ai = AI(mesin, model, url)
    try:
        if ai.mesin == "ollama":
            with urllib.request.urlopen(ai.url + "/api/tags", timeout=10) as r:
                ada = [m["name"] for m in json.loads(r.read())["models"]]
        else:
            with urllib.request.urlopen(ai.url + "/v1/models", timeout=10) as r:
                ada = [m["id"] for m in json.loads(r.read())["data"]]
    except Exception as e:
        print(f"GAGAL terhubung ke {ai.url}: {e}")
        print("Pastikan Ollama / LM Studio sudah berjalan.")
        return 1
    print("Terhubung. Model tersedia:", ", ".join(ada) or "(belum ada)")
    if model and model not in ada and f"{model}:latest" not in ada:
        print(f"Model '{model}' belum diunduh. Jalankan: ollama pull {model}")
        return 1
    if model:
        print("Tes narasi:", ai.tanya("Tulis satu kalimat pembuka laporan pengawasan mingguan."))
    return 0


if __name__ == "__main__":
    import sys
    a = sys.argv[1:] + ["", "", ""]
    raise SystemExit(cek(a[0] or "ollama", a[1], a[2]))
