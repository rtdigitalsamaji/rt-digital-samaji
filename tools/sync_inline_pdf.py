#!/usr/bin/env python3
"""
sync_inline_pdf.py - Menyalin web/assets/web-pdf.js ke dalam gas-source/dashboard.html
(blok <script id="rtDigitalPdfRenderer">), supaya versi Apps Script memakai kode cetak PDF
yang SAMA dengan versi web & APK.

Pemakaian (dari folder utama repo):   python tools/sync_inline_pdf.py
Jalankan setiap kali web/assets/web-pdf.js diubah, lalu salin gas-source/dashboard.html
ke proyek Apps Script (dashboard.html).
"""
import re, sys, pathlib

ROOT = pathlib.Path(__file__).resolve().parent.parent
JS = (ROOT / "web" / "assets" / "web-pdf.js").read_text(encoding="utf-8").replace("\r\n", "\n")
TARGET = ROOT / "gas-source" / "dashboard.html"

if "</script" in JS.lower():
    sys.exit("GAGAL: web-pdf.js mengandung '</script' sehingga tidak aman disisipkan inline.")

raw = TARGET.read_text(encoding="utf-8")
crlf = "\r\n" in raw
t = raw.replace("\r\n", "\n")
pat = re.compile(r'(<script id="rtDigitalPdfRenderer">)[\s\S]*?(</script>)')
if not pat.search(t):
    sys.exit("GAGAL: blok <script id=\"rtDigitalPdfRenderer\"> tidak ditemukan di gas-source/dashboard.html")
t = pat.sub(lambda m: m.group(1) + "\n" + JS.rstrip("\n") + "\n  " + m.group(2), t, count=1)
TARGET.write_text(t.replace("\n", "\r\n") if crlf else t, encoding="utf-8", newline="")
print("OK  gas-source/dashboard.html : blok PDF inline disinkronkan dari web/assets/web-pdf.js")
