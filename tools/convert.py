#!/usr/bin/env python3
"""
convert.py - Mengubah index.html & dashboard.html versi Apps Script (gas-source/)
menjadi versi web statis (web/) untuk GitHub + Cloudflare Pages + APK.

Pemakaian (dari folder utama repo):   python tools/convert.py

Skrip ini HANYA membaca gas-source/ dan menulis web/index.html + web/dashboard.html.
Jika ada pola yang tidak ditemukan, skrip berhenti dengan pesan jelas (bukan diam-diam salah).
"""
import re, sys, pathlib

ROOT = pathlib.Path(__file__).resolve().parent.parent
SRC = ROOT / "gas-source"
OUT = ROOT / "web"

HEAD_INJECT = (
    "<link rel=\"manifest\" href=\"manifest.webmanifest\">\n"
    "<meta name=\"theme-color\" content=\"#0d6efd\">\n"
    "<link rel=\"icon\" type=\"image/png\" href=\"assets/icons/icon-192.png\">\n"
    "<link rel=\"apple-touch-icon\" href=\"assets/icons/icon-192.png\">\n"
    "<script src=\"config.js\"></script>\n"
    "<script src=\"assets/gas-bridge.js\"></script>\n"
    "<script src=\"assets/web-pdf.js\"></script>\n"
    "<script src=\"assets/native-shim.js\"></script>\n"
)

def must_sub(pattern, repl, text, label, flags=0, min_count=1, count=0):
    new, n = re.subn(pattern, repl, text, count=count, flags=flags)
    if n < min_count:
        sys.exit("GAGAL konversi: pola \x27%s\x27 tidak ditemukan (ditemukan %d, butuh >= %d). "
                 "Struktur index/dashboard kemungkinan berubah." % (label, n, min_count))
    return new, n

def convert(name, is_index):
    t = (SRC / name).read_text(encoding="utf-8")

    # 1) Suntik bridge di <head> (urutan: config -> bridge -> web-pdf -> native shim)
    t, _ = must_sub(r"(<head[^>]*>)", lambda m: m.group(1) + "\n" + HEAD_INJECT, t, name + " <head>", flags=re.I, count=1)

    # 2) Brand settings yang tadinya di-inject server -> dari cache bridge (window.__RT_BRAND__)
    t, _ = must_sub(r"<\?!=\s*JSON\.stringify\(BrandSettings \|\| \{\}\)[^?]*\?>",
                    "(window.__RT_BRAND__ || {})", t, name + " BrandSettings")

    # 3) Khusus dashboard: goToPublicHome bergantung pada kata script.google.com
    if not is_index:
        t, _ = must_sub(r"target\.indexOf\(\x27script\.google\.com\x27\) === -1", "!target", t, "goToPublicHome cond")

    # 4) getScriptUrl() -> URL relatif halaman statis
    t, _ = must_sub(r"<\?=\s*getScriptUrl\(\);?\s*\?>\?page=dashboard", "dashboard.html", t, name + " ?page=dashboard", min_count=0)
    t, _ = must_sub(r"<\?=\s*getScriptUrl\(\);?\s*\?>", "index.html", t, name + " getScriptUrl", min_count=1)

    # 5) Tidak boleh ada scriptlet tersisa
    left = re.findall(r"<\?[=!]?", t)
    if left:
        sys.exit("GAGAL konversi: masih ada %d scriptlet di %s" % (len(left), name))

    # 6) Kompatibilitas link lama ?page=dashboard pada index
    if is_index:
        redirect = ("<script>try{var _p=new URLSearchParams(location.search).get(\x27page\x27);"
                    "if(_p&&_p.toLowerCase()===\x27dashboard\x27){location.replace(\x27dashboard.html\x27);}}catch(e){}</script>\n")
        t, _ = must_sub(r"(<head[^>]*>)", lambda m: m.group(1) + "\n" + redirect, t, name + " redirect", flags=re.I)

    OUT.mkdir(exist_ok=True)
    (OUT / name).write_text(t, encoding="utf-8")
    print("OK  %-15s %8d byte" % (name, len(t.encode("utf-8"))))

if __name__ == "__main__":
    convert("index.html", True)
    convert("dashboard.html", False)
    print("Selesai. File ada di web/")
