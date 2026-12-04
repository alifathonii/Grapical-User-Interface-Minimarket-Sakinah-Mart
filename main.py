# -*- coding: utf-8 -*-
"""
==============================================================================
 Sakinah Mart Inventory Management System  -  Persediaan Minimarket Sakinah Mart
==============================================================================
 Versi 1.1 (Tema Sakinah Mart: putih & hijau)   |   Python 3.8+   |   Tkinter (Matplotlib & Pillow opsional)

 Aplikasi pencatatan dan monitoring persediaan (inventory) Minimarket Sakinah Mart.
 Data resmi (50 barang + 100 transaksi) bersumber dari Excel Sakinah_Mart_Final_Corrected.xlsx
 dan tertanam pada berkas ini (lihat SAKINAH_PRODUCTS / SAKINAH_TRANSACTIONS). Struktur data
 mengikuti formulir observasi inventory:

   No | Jenis | Kode Barang | Nama Barang/Produk | Kategori | Satuan | Stok Awal |
   Stok Minimum | Harga per Unit | Tanggal Transaksi | Jenis Transaksi |
   Jumlah Transaksi | Keterangan

 Rumus utama
   Stok Akhir      = Stok Awal + Total Masuk - Total Keluar
   Nilai Persediaan = Stok Akhir x Harga per Unit
   Titik Pesan Ulang (ROP) = Rata-rata Keluar/Hari x Lead Time + Stok Minimum

 Catatan penting
   Stok awal dicatat SATU KALI pada data barang (awal observasi) dan tidak
   dihitung sebagai transaksi masuk. Hanya transaksi Masuk/Keluar yang
   mengubah stok setelah periode observasi dimulai.

 Data & migrasi
   Database : sakinah_mart_data.json (dibuat otomatis dari data Excel pada peluncuran pertama,
              tidak diisi ulang pada peluncuran berikutnya).
   Pemeriksaan: python Sakinah_Mart_Inventory.py --test-validasi-sakinah
                python Sakinah_Mart_Inventory.py --test-sakinah

 Akun awal   :  admin / snackberkah123   (hak akses penuh)
                staf  / staf12345        (staf gudang, akses terbatas)

 Pintasan    :  F1-F8 pindah halaman | F11 layar penuh | Esc keluar layar penuh
                F9 simpan transaksi (halaman Transaksi) | Ctrl+F cari
                Ctrl+N tambah data pada halaman aktif | Ctrl+E ekspor CSV
==============================================================================
"""
import copy
import csv
import datetime as dt
import hashlib
import json
import math
import os
import random
import re
import shutil
import subprocess
import sys
import tempfile
import time
from collections import defaultdict

import tkinter as tk
import tkinter.font as tkfont
from tkinter import filedialog, messagebox, simpledialog, ttk

try:
    import matplotlib

    matplotlib.use("TkAgg")
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg  # noqa: E402
    from matplotlib.figure import Figure  # noqa: E402

    MPL_OK = True
except Exception:  # Matplotlib opsional, grafik diganti keterangan teks
    MPL_OK = False

try:
    from PIL import Image, ImageTk

    PIL_OK = True
except ImportError:  # Foto produk memerlukan Pillow
    PIL_OK = False

try:
    import pygame

    PYGAME_OK = True
except ImportError:
    PYGAME_OK = False

# Layar resolusi tinggi di Windows: tampil tajam, bukan buram
if sys.platform.startswith("win"):
    try:
        import ctypes

        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

APP_NAME = "Sakinah Mart Inventory Management System"
APP_SHORT = "Sakinah Mart"
APP_VERSION = "1.1"
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_FILE = os.path.join(BASE_DIR, "sakinah_mart_data.json")
# Berkas data versi Sakinah Mart (lama): tidak pernah dibaca sebagai data Sakinah Mart; hanya dicadangkan.
LEGACY_DATA_FILE = os.path.join(BASE_DIR, "inventori_data.json")
BACKUP_DIR = os.path.join(BASE_DIR, "backup")
MASCOT_FILE = os.path.join(BASE_DIR, "maskot_sakinah.jpg")
DEFAULT_PASSWORD = "snackberkah123"
DEFAULT_STAF_PASSWORD = "staf12345"


# ==============================================================================
#  TEMA & HELPER TAMPILAN
# ==============================================================================
class T:
    """Token desain: warna, font, skala layar."""

    PRIMARY = "#087A3D"
    PRIMARY_DARK = "#066332"
    PRIMARY_SOFT = "#E8F4EC"
    PRIMARY_SOFT2 = "#CFE8D8"
    ACCENT = "#B5D928"
    ACCENT_SOFT = "#F3F9DA"

    SIDEBAR = "#153D2B"
    SIDEBAR_HOVER = "#1E5039"
    SIDEBAR_TEXT = "#E3F1E8"
    SIDEBAR_MUTED = "#8DB09E"

    BG = "#F7FAF5"
    CARD = "#FFFFFF"
    BORDER = "#E5ECE6"
    TEXT = "#153D2B"
    MUTED = "#718078"
    SUBTLE = "#A5B2AA"

    SUCCESS = "#2E9E5B"
    SUCCESS_SOFT = "#E3F5E9"
    DANGER = "#D32F2F"
    DANGER_SOFT = "#FDECEA"
    WARN = "#E08A00"
    WARN_SOFT = "#FFF4DB"
    INFO = "#2E8BC0"
    INFO_SOFT = "#E1F1F9"
    VIOLET = "#2F9E8F"
    VIOLET_SOFT = "#E0F4F1"

    FONT = "Helvetica"
    EMOJI = "Helvetica"
    MONO = "Courier"
    SCALE = 1.0


# ==============================================================================
#  DESAIN SAKINAH: gradasi warna logo + logo tertanam
#  Warna diambil dari logo Sakinah Group: hijau #0B9A4A, hijau tua #087A3A, hijau limau #A6C81E.
# ==============================================================================

BRAND_GRADIENT = ["#06793A", "#0B9A4A", "#A6C81E"]

# LOGO_B64 dipindahkan ke folder assets/branding (Pillow).

# Foto branding dibaca dari folder lokal; ekstensi boleh PNG/JPG/WEBP.
BRANDING_DIR = os.path.join(BASE_DIR, "assets", "branding")
BRANDING_EXTS = (".png", ".jpg", ".jpeg", ".webp", ".avif")
_BRANDING_PATH_CACHE = {}


def branding_path(stem):
    """Cari gambar sesuai nama file tanpa peka kapitalisasi atau ekstensi."""
    if stem in _BRANDING_PATH_CACHE:
        cached = _BRANDING_PATH_CACHE[stem]
        if cached is not None and os.path.isfile(cached):
            return cached
    try:
        filenames = os.listdir(BRANDING_DIR)
    except OSError:
        return None
    matched = None
    for ext in BRANDING_EXTS:
        expected = (stem + ext).casefold()
        for filename in filenames:
            if filename.casefold() == expected:
                matched = os.path.join(BRANDING_DIR, filename)
                break
        if matched:
            break
    _BRANDING_PATH_CACHE[stem] = matched
    return matched


_LOGO_CACHE = {}


def sakinah_logo(kind="clean", width=200):
    """Logo eksternal menggunakan Pillow. Semua ukuran memakai satu file asli."""
    width = max(1, int(width))
    key = (kind, width)
    if key in _LOGO_CACHE:
        return _LOGO_CACHE[key]
    result = None
    try:
        path = branding_path("logo_sakinah")
        if path is not None and PIL_OK:
            with Image.open(path) as original:
                image = original.convert("RGBA")
                height = max(1, round(image.height * width / image.width))
                image = image.resize((width, height), Image.Resampling.LANCZOS)
                if kind == "plate":
                    backing = Image.new("RGBA", image.size, "white")
                    backing.alpha_composite(image)
                    image = backing
                result = ImageTk.PhotoImage(image)
    except (OSError, ValueError, tk.TclError) as error:
        print(f"[Branding] Logo gagal dimuat: {error}", file=sys.stderr)
    _LOGO_CACHE[key] = result
    return result


# STORE_PHOTO_JPG dipindahkan ke folder assets/branding (Pillow).
# STORE_PHOTO_PNG dipindahkan ke folder assets/branding (Pillow).
_PHOTO_CACHE = {}


def storefront_photo_pil(w, h, bg="#FFFFFF", fade=0.42):
    """Foto gedung eksternal; efek fade kiri tetap sama."""
    from PIL import ImageOps
    path = branding_path("gedung_sakinah")
    if path is None:
        raise FileNotFoundError("assets/branding/gedung_sakinah.(png/jpg/webp) tidak ditemukan")
    with Image.open(path) as original:
        im = ImageOps.fit(original.convert("RGB"), (int(w), int(h)), Image.Resampling.LANCZOS,
                          centering=(0.5, 0.45))
    fw = max(2, int(w * fade))
    row = Image.new("L", (w, 1), 255)
    pix = row.load()
    for x in range(fw):
        t = x / float(fw - 1)
        pix[x, 0] = int(255 * t * t * (3 - 2 * t))
    mask = row.resize((w, h), Image.Resampling.NEAREST)
    return Image.composite(im, Image.new("RGB", (w, h), bg), mask)


def storefront_photo(w, h, bg="#FFFFFF"):
    """Mengembalikan PhotoImage gedung dengan Pillow, bukan Base64."""
    key = (int(w), int(h), bg)
    if key in _PHOTO_CACHE:
        return _PHOTO_CACHE[key]
    img = None
    try:
        if PIL_OK:
            img = ImageTk.PhotoImage(storefront_photo_pil(int(w), int(h), bg))
    except (OSError, ValueError, tk.TclError) as error:
        print(f"[Branding] Foto gedung gagal dimuat: {error}", file=sys.stderr)
    if len(_PHOTO_CACHE) > 6:
        _PHOTO_CACHE.clear()
    _PHOTO_CACHE[key] = img
    return img


def _hex_rgb(c):
    c = c.lstrip("#")
    return int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16)


def gradient_colors(stops, n):
    """Daftar n warna hex yang bergradasi melewati seluruh 'stops'."""
    n = max(1, int(n))
    if len(stops) == 1 or n == 1:
        return [stops[0]] * n
    out = []
    segs = len(stops) - 1
    for i in range(n):
        t = i / float(n - 1) * segs
        k = min(int(t), segs - 1)
        f = t - k
        a, b = _hex_rgb(stops[k]), _hex_rgb(stops[k + 1])
        out.append("#%02X%02X%02X" % tuple(int(round(a[j] + (b[j] - a[j]) * f)) for j in range(3)))
    return out


class GradientCanvas(tk.Canvas):
    """Kanvas berlatar gradasi (horizontal/vertikal). decorate(canvas, w, h) menggambar isi di atasnya."""

    def __init__(self, master, stops=None, vertical=False, decorate=None, **kw):
        self.stops = list(stops or BRAND_GRADIENT)
        self.vertical, self.decorate, self._logo = vertical, decorate, None
        kw.setdefault("bg", self.stops[0])
        super().__init__(master, highlightthickness=0, bd=0, **kw)
        self.bind("<Configure>", lambda e: self.paint())

    def set_logo(self, image):
        self._logo = image
        self.paint()

    def paint(self):
        w, h = self.winfo_width(), self.winfo_height()
        self.delete("grad")
        self.delete("deco")
        if w < 4 or h < 4:
            return
        length = h if self.vertical else w
        step = max(1, length // 220)
        cols = gradient_colors(self.stops, int(math.ceil(length / float(step))))
        for i, col in enumerate(cols):
            a = i * step
            if self.vertical:
                self.create_rectangle(0, a, w, a + step + 1, fill=col, outline="", tags="grad")
            else:
                self.create_rectangle(a, 0, a + step + 1, h, fill=col, outline="", tags="grad")
        if self._logo is not None:
            self.create_image(w // 2, h // 2, image=self._logo, tags="deco")
        if self.decorate:
            self.decorate(self, w, h)


STATUS_STYLE = {
    "Habis": (T.DANGER, T.DANGER_SOFT),
    "Menipis": (T.WARN, T.WARN_SOFT),
    "Waspada": ("#A16207", "#FEF9C3"),
    "Aman": (T.SUCCESS, T.SUCCESS_SOFT),
    "Nonaktif": (T.MUTED, "#E9F2EB"),
}

CHART_COLORS = ["#0B9A4A", "#A6C81E", "#2F9E8F", "#2E8BC0", "#E39A1B", "#0F5B2C",
                "#4C9F70", "#C0CA33", "#D64545", "#64748B"]


def px(n):
    """Ubah ukuran piksel mengikuti skala layar (DPI)."""
    return int(round(n * T.SCALE))


def F(size=10, weight="normal"):
    return (T.FONT, size, weight)


def FE(size=20):
    return (T.EMOJI, size)


def init_theme(root):
    families = set(tkfont.families(root))
    for name in ("Inter", "Segoe UI", "SF Pro Text", "Helvetica Neue", "Noto Sans",
                 "DejaVu Sans", "Arial"):
        if name in families:
            T.FONT = name
            break
    if sys.platform.startswith("win") and "Segoe UI Emoji" in families:
        T.EMOJI = "Segoe UI Emoji"
    elif sys.platform == "darwin":
        T.EMOJI = "Apple Color Emoji"
    else:
        T.EMOJI = T.FONT
    for name in ("Consolas", "Menlo", "DejaVu Sans Mono", "Courier New", "Courier"):
        if name in families:
            T.MONO = name
            break
    try:
        T.SCALE = max(1.0, root.winfo_fpixels("1i") / 96.0)
    except tk.TclError:
        T.SCALE = 1.0


def shade(color, amount):
    """Gelapkan (amount negatif) atau terangkan (positif) warna hex."""
    c = color.lstrip("#")
    r, g, b = (int(c[i:i + 2], 16) for i in (0, 2, 4))

    def adj(v):
        return max(0, min(255, v + int(255 * amount / 100.0)))

    return "#%02x%02x%02x" % (adj(r), adj(g), adj(b))


# ==============================================================================
#  HELPER FORMAT, ANGKA & TANGGAL
# ==============================================================================
HARI = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"]
BULAN = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli",
         "Agustus", "September", "Oktober", "November", "Desember"]
BULAN_PENDEK = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"]


def rp(n):
    """Format rupiah gaya Indonesia: Rp 21.000"""
    try:
        n = int(round(float(n)))
    except (TypeError, ValueError):
        n = 0
    sign = "-" if n < 0 else ""
    return (sign + "Rp " + f"{abs(n):,}").replace(",", ".")

def rp_short(n):
    n = float(n)
    if abs(n) >= 1_000_000_000:
        return f"{n / 1_000_000_000:.1f}".rstrip("0").rstrip(".") + " M"
    if abs(n) >= 1_000_000:
        return f"{n / 1_000_000:.1f}".rstrip("0").rstrip(".") + " jt"
    if abs(n) >= 1000:
        return f"{n / 1000:.0f} rb"
    return f"{n:.0f}"

def num(n):
    """Angka bulat dengan pemisah ribuan titik: 1.250"""
    try:
        n = int(round(float(n)))
    except (TypeError, ValueError):
        n = 0
    return (("-" if n < 0 else "") + f"{abs(n):,}").replace(",", ".")


def dec(n, digits=1):
    """Angka desimal gaya Indonesia: 1.234,5"""
    try:
        text = f"{float(n):,.{digits}f}"
    except (TypeError, ValueError):
        text = f"{0:,.{digits}f}"
    return text.replace(",", "§").replace(".", ",").replace("§", ".")


def pct(n, digits=0):
    return dec(n, digits) + "%"


def parse_int(text):
    digits = "".join(ch for ch in str(text) if ch.isdigit())
    return int(digits) if digits else 0


def parse_float(text, default=0.0):
    try:
        return float(str(text).strip().replace(",", "."))
    except ValueError:
        return default


def safe_div(a, b, default=0.0):
    try:
        return a / b if b else default
    except (TypeError, ZeroDivisionError):
        return default


def ceil_int(x):
    return int(math.ceil(x - 1e-9))


def clamp(v, lo, hi):
    return max(lo, min(hi, v))


def trunc(text, n):
    text = str(text)
    return text if len(text) <= n else text[:max(1, n - 1)] + "…"


def tgl_panjang(d):
    return f"{HARI[d.weekday()]}, {d.day} {BULAN[d.month - 1]} {d.year}"


def tgl_pendek(d):
    if isinstance(d, str):
        d = parse_date(d)
    if not d:
        return "-"
    return f"{d.day} {BULAN_PENDEK[d.month - 1]} {d.year}"


def now_str():
    return dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def today_iso():
    return dt.date.today().isoformat()


# Tanggal acuan analisis. Data resmi Sakinah Mart memuat transaksi bertanggal 05 dan 30 November 2026.
# Selama tanggal sistem masih lebih awal dari transaksi terakhir, dashboard/analisis memakai tanggal
# transaksi terakhir sebagai "hari ini" agar angka berasal dari data sebenarnya (bukan kosong).
# Setelah tanggal sistem melewatinya, tanggal sistem yang dipakai. Tanggal default input
# transaksi baru tetap tanggal sistem (today_iso).
_ASOF = {"date": None}


def ref_today():
    real = dt.date.today()
    last = _ASOF["date"]
    return last if last and last > real else real


def laba_text(d):
    """Teks laba kotor; 'n/a' bila HPP belum pernah diisi (Excel Sakinah Mart tidak memuat HPP)."""
    return rp(d["laba"]) if d.get("has_hpp", True) else "n/a (HPP belum diisi)"


def parse_date(text):
    """Terima TTTT-BB-HH, HH-BB-TTTT, HH/BB/TTTT atau TTTT/BB/HH. None bila tidak valid."""
    if isinstance(text, dt.date):
        return text
    text = str(text or "").strip()
    if not text:
        return None
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%Y/%m/%d", "%d.%m.%Y"):
        try:
            return dt.datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def hash_pw(text):
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def trx_key(t):
    """Urutan kronologis transaksi: tanggal, waktu catat, lalu nomor."""
    return (t["tanggal"], t.get("waktu", ""), t["id"])


def stock_status(stok, minimum):
    if stok <= 0:
        return "Habis"
    if stok <= minimum:
        return "Menipis"
    if stok <= minimum * 1.5:
        return "Waspada"
    return "Aman"


# ==============================================================================
#  KONSTANTA DOMAIN
# ==============================================================================
DEFAULT_CATEGORIES = ["Buah", "Sabun/Detergen", "Food", "Non Food", "Sembako"]
DEFAULT_UNITS = ["kg", "dus", "karton", "karung", "pcs", "pouch", "kaleng"]
KODE_PREFIX = {"Buah": "BH", "Sabun/Detergen": "DET", "Food": "FOD", "Non Food": "NFD", "Sembako": "SMB"}

ALASAN_MASUK = ["Pembelian", "Retur pelanggan", "Penyesuaian opname", "Hasil produksi",
                "Lainnya"]
ALASAN_KELUAR = ["Penjualan", "Barang rusak", "Kedaluwarsa", "Sampel/promosi",
                 "Penyesuaian opname", "Lainnya"]
ALASAN_PERMINTAAN = ("Penjualan", "Sampel/promosi")
JENIS_TRX = ["Masuk", "Keluar"]
ROLES = ["Admin", "Staf"]
ORDER_STATUS = ["Draft", "Dipesan", "Diterima", "Dibatalkan"]
ORDER_JENIS = ["Pembelian", "Produksi"]

# ==============================================================================
#  DATA RESMI SAKINAH MART (sumber: Sakinah_Mart_Final_Corrected.xlsx, sheet 'Inventaris')
#  Dibuat otomatis dari Excel; tidak ada angka yang dikarang atau dikoreksi.
# ==============================================================================
SAKINAH_DATASET_ID = "sakinah_mart_excel_v1"
SAKINAH_EXCEL_NAME = "Sakinah_Mart_Final_Corrected.xlsx"
SAKINAH_START_DATE = "2026-11-05"   # tanggal transaksi pertama pada Excel (Hari ke-1)
# (No, Jenis/kelompok, Kode, Nama, Kategori turunan, Satuan, Stok awal, Stok minimum, Harga/unit,
#  Konversi, Catatan produk, Stok akhir menurut keterangan Excel)
SAKINAH_PRODUCTS = [
    (1, 'Buah', 'BH001', 'Pisang Cavendish', 'Pisang', 'kg', 15, 10, 20000, '', '', 80),
    (2, 'Buah', 'BH002', 'Apel Fuji', 'Apel', 'kg', 20, 10, 35000, '', '', 80),
    (3, 'Buah', 'BH003', 'Jeruk Medan', 'Jeruk', 'kg', 25, 15, 25000, '', '', 115),
    (4, 'Buah', 'BH004', 'Pir Century', 'Pir', 'kg', 15, 10, 30000, '', '', 75),
    (5, 'Buah', 'BH005', 'Semangka Merah', 'Semangka', 'kg', 20, 10, 10000, '', '', 110),
    (6, 'Sabun/Detergen', 'DET006', 'Rinso Anti Noda 770g', 'Detergen Bubuk', 'dus', 15, 5, 240000, '1 dus=12 pcs', '1 dus=12 pcs', 17),
    (7, 'Sabun/Detergen', 'DET007', 'Daia Bunga 1.8kg', 'Detergen Bubuk', 'dus', 18, 5, 180000, '1 dus=6 pcs', '1 dus=6 pcs', 18),
    (8, 'Sabun/Detergen', 'DET008', 'SoKlin Liquid 750ml', 'Detergen Cair', 'dus', 12, 5, 180000, '1 dus=12 pouch', '1 dus=12 pouch', 17),
    (9, 'Sabun/Detergen', 'DET009', 'Gentle Gen 700ml', 'Detergen Cair', 'dus', 10, 5, 180000, '1 dus=12 btl', '1 dus=12 btl', 14),
    (10, 'Sabun/Detergen', 'DET010', 'Lifebuoy Body Wash 450ml', 'Sabun Mandi', 'dus', 12, 5, 480000, '1 dus=24 pouch', '1 dus=24 pouch', 12),
    (11, 'Sabun/Detergen', 'DET011', 'Sunlight Jeruk Nipis 755ml', 'Sabun Cuci Piring', 'dus', 20, 8, 216000, '1 dus=12 pouch', '1 dus=12 pouch', 20),
    (12, 'Sabun/Detergen', 'DET012', 'Mama Lemon 780ml', 'Sabun Cuci Piring', 'dus', 15, 5, 180000, '1 dus=12 pouch', '1 dus=12 pouch', 17),
    (13, 'Sabun/Detergen', 'DET013', 'Downy Mystique 900ml', 'Pelembut', 'dus', 10, 5, 300000, '1 dus=12 pouch', '1 dus=12 pouch', 15),
    (14, 'Sabun/Detergen', 'DET014', 'Molto Pewangi 820ml', 'Pewangi', 'dus', 12, 5, 240000, '1 dus=12 pouch', '1 dus=12 pouch', 12),
    (15, 'Sabun/Detergen', 'DET015', 'Wipol Karbol 780ml', 'Pembersih Lantai', 'dus', 12, 5, 216000, '1 dus=12 pouch', '1 dus=12 pouch', 14),
    (16, 'Food', 'FOD016', 'Indomie Goreng', 'Mi Instan', 'dus', 25, 10, 120000, '1 dus=40 bungkus', '1 dus=40 bungkus', 25),
    (17, 'Food', 'FOD017', 'Indomie Kari Ayam', 'Mi Instan', 'dus', 20, 10, 115000, '1 dus=40 bungkus', '1 dus=40 bungkus', 22),
    (18, 'Food', 'FOD018', 'Aqua 600ml', 'Air Mineral', 'karton', 30, 15, 72000, '1 ktn=24 btl', '1 ktn=24 btl', 30),
    (19, 'Food', 'FOD019', 'Le Minerale 600ml', 'Air Mineral', 'karton', 25, 15, 70000, '1 ktn=24 btl', '1 ktn=24 btl', 30),
    (20, 'Food', 'FOD020', 'Teh Pucuk Harum 350ml', 'Minuman', 'karton', 20, 10, 84000, '1 ktn=24 btl', '1 ktn=24 btl', 22),
    (21, 'Food', 'FOD021', 'Ultra Milk Coklat 250ml', 'Susu UHT', 'karton', 15, 8, 144000, '1 ktn=24 kotak', '1 ktn=24 kotak', 15),
    (22, 'Food', 'FOD022', 'Sari Roti Tawar', 'Roti', 'pcs', 15, 5, 17000, '', 'Masa simpan pendek', 15),
    (23, 'Food', 'FOD023', 'Roma Kelapa 300g', 'Biskuit', 'pcs', 40, 20, 12000, '', 'Jual per pcs', 45),
    (24, 'Food', 'FOD024', 'Oreo Original 133g', 'Biskuit', 'pcs', 50, 20, 10000, '', 'Jual per pcs', 50),
    (25, 'Food', 'FOD025', 'Tango Wafer Coklat 130g', 'Wafer', 'pcs', 45, 15, 8000, '', 'Jual per pcs', 47),
    (26, 'Food', 'FOD026', 'Chitato Sapi Panggang 68g', 'Snack', 'pcs', 60, 25, 11000, '', 'Jual per pcs', 60),
    (27, 'Food', 'FOD027', 'Taro Net 65g', 'Snack', 'pcs', 50, 20, 6000, '', 'Jual per pcs', 55),
    (28, 'Food', 'FOD028', 'SilverQueen Cashew 62g', 'Cokelat', 'pcs', 30, 10, 15000, '', 'Jual per pcs', 32),
    (29, 'Food', 'FOD029', 'Beng-Beng Share It 300g', 'Wafer', 'pouch', 20, 10, 35000, '', 'Jual per pouch', 20),
    (30, 'Food', 'FOD030', 'Bear Brand 189ml', 'Susu', 'kaleng', 40, 15, 10000, '', 'Jual per kaleng', 42),
    (31, 'Non Food', 'NFD031', 'Paseo Smart Tissue 250s', 'Tisu', 'dus', 4, 2, 720000, '1 dus=40 pack', '1 dus=40 pack', 7),
    (32, 'Non Food', 'NFD032', 'Pepsodent Pencegah 190g', 'Pasta Gigi', 'dus', 3, 1, 576000, '1 dus=48 tube', '1 dus=48 tube', 7),
    (33, 'Non Food', 'NFD033', 'Ciptadent Sikat Gigi', 'Sikat Gigi', 'dus', 2, 1, 360000, '1 dus=72 pcs', '1 dus=72 pcs', 5),
    (34, 'Non Food', 'NFD034', 'Charm Cooling Fresh', 'Pembalut', 'dus', 3, 1, 432000, '1 dus=24 pack', '1 dus=24 pack', 7),
    (35, 'Non Food', 'NFD035', 'Baygon Aerosol 600ml', 'Obat Nyamuk', 'dus', 4, 2, 420000, '1 dus=12 kaleng', '1 dus=12 kaleng', 7),
    (36, 'Non Food', 'NFD036', 'Stella Air Freshener', 'Pengharum', 'dus', 3, 1, 336000, '1 dus=12 kaleng', '1 dus=12 kaleng', 7),
    (37, 'Non Food', 'NFD037', 'Mitu Baby Wipes', 'Tisu Basah', 'dus', 2, 1, 360000, '1 dus=24 pack', '1 dus=24 pack', 5),
    (38, 'Non Food', 'NFD038', 'Kapas Selection 50g', 'Kapas', 'dus', 3, 1, 240000, '1 dus=24 pack', '1 dus=24 pack', 7),
    (39, 'Non Food', 'NFD039', 'Hansaplast Amplop', 'Plester', 'dus', 4, 1, 288000, '1 dus=24 box', '1 dus=24 box', 7),
    (40, 'Non Food', 'NFD040', 'Zwitsal Baby Bath 200ml', 'Sabun Bayi', 'dus', 2, 1, 480000, '1 dus=24 botol', '1 dus=24 botol', 6),
    (41, 'Sembako', 'SMB041', 'Beras Sania Premium 5kg', 'Beras', 'karung', 15, 5, 75000, '1 karung=5kg', '1 karung=5kg', 20),
    (42, 'Sembako', 'SMB042', 'Beras Rojo Lele 5kg', 'Beras', 'karung', 10, 5, 70000, '1 karung=5kg', '1 karung=5kg', 15),
    (43, 'Sembako', 'SMB043', 'Bimoli Minyak Goreng 2L', 'Minyak Goreng', 'dus', 12, 5, 210000, '1 dus=6 pouch', '1 dus=6 pouch', 17),
    (44, 'Sembako', 'SMB044', 'Sunco Minyak Goreng 2L', 'Minyak Goreng', 'dus', 10, 5, 216000, '1 dus=6 pouch', '1 dus=6 pouch', 15),
    (45, 'Sembako', 'SMB045', 'Gulaku Gula Pasir 1kg', 'Gula Pasir', 'dus', 15, 5, 384000, '1 dus=24 pcs', '1 dus=24 pcs', 20),
    (46, 'Sembako', 'SMB046', 'Segitiga Biru Terigu 1kg', 'Tepung', 'dus', 8, 3, 144000, '1 dus=12 pcs', '1 dus=12 pcs', 13),
    (47, 'Sembako', 'SMB047', 'Telur Ayam Negeri', 'Telur', 'dus', 10, 3, 405000, '1 dus=15kg', '1 dus=15kg', 15),
    (48, 'Sembako', 'SMB048', 'Garam Kapal 500g', 'Garam', 'dus', 5, 2, 100000, '1 dus=40 pack', '1 dus=40 pack', 10),
    (49, 'Sembako', 'SMB049', 'Bango Kecap Manis 520ml', 'Kecap', 'dus', 6, 2, 300000, '1 dus=12 pouch', '1 dus=12 pouch', 11),
    (50, 'Sembako', 'SMB050', 'ABC Saus Sambal 380ml', 'Saus', 'dus', 5, 2, 180000, '1 dus=12 btl', '1 dus=12 btl', 10),
]

# (Baris Excel, Kode, Tanggal, Jenis transaksi, Jumlah, Keterangan asli)
SAKINAH_TRANSACTIONS = [
    (2, 'BH001', '2026-11-05', 'Masuk', 150, 'S.Akhir=80 kg (A:15+M:150-K:85)'),
    (3, 'BH001', '2026-11-30', 'Keluar', 85, 'Penjualan Bulan Nov'),
    (4, 'BH002', '2026-11-05', 'Masuk', 130, 'S.Akhir=80 kg (A:20+M:130-K:70)'),
    (5, 'BH002', '2026-11-30', 'Keluar', 70, 'Penjualan Bulan Nov'),
    (6, 'BH003', '2026-11-05', 'Masuk', 180, 'S.Akhir=115 kg (A:25+M:180-K:90)'),
    (7, 'BH003', '2026-11-30', 'Keluar', 90, 'Penjualan Bulan Nov'),
    (8, 'BH004', '2026-11-05', 'Masuk', 120, 'S.Akhir=75 kg (A:15+M:120-K:60)'),
    (9, 'BH004', '2026-11-30', 'Keluar', 60, 'Penjualan Bulan Nov'),
    (10, 'BH005', '2026-11-05', 'Masuk', 170, 'S.Akhir=110 kg (A:20+M:170-K:80)'),
    (11, 'BH005', '2026-11-30', 'Keluar', 80, 'Penjualan Bulan Nov'),
    (12, 'DET006', '2026-11-05', 'Masuk', 60, '1 dus=12 pcs. S.Akhir=17'),
    (13, 'DET006', '2026-11-30', 'Keluar', 58, 'Penjualan Bulan Nov'),
    (14, 'DET007', '2026-11-05', 'Masuk', 60, '1 dus=6 pcs. S.Akhir=18'),
    (15, 'DET007', '2026-11-30', 'Keluar', 60, 'Penjualan Bulan Nov'),
    (16, 'DET008', '2026-11-05', 'Masuk', 60, '1 dus=12 pouch. S.Akhir=17'),
    (17, 'DET008', '2026-11-30', 'Keluar', 55, 'Penjualan Bulan Nov'),
    (18, 'DET009', '2026-11-05', 'Masuk', 60, '1 dus=12 btl. S.Akhir=14'),
    (19, 'DET009', '2026-11-30', 'Keluar', 56, 'Penjualan Bulan Nov'),
    (20, 'DET010', '2026-11-05', 'Masuk', 60, '1 dus=24 pouch. S.Akhir=12'),
    (21, 'DET010', '2026-11-30', 'Keluar', 60, 'Penjualan Bulan Nov'),
    (22, 'DET011', '2026-11-05', 'Masuk', 60, '1 dus=12 pouch. S.Akhir=20'),
    (23, 'DET011', '2026-11-30', 'Keluar', 60, 'Penjualan Bulan Nov'),
    (24, 'DET012', '2026-11-05', 'Masuk', 60, '1 dus=12 pouch. S.Akhir=17'),
    (25, 'DET012', '2026-11-30', 'Keluar', 58, 'Penjualan Bulan Nov'),
    (26, 'DET013', '2026-11-05', 'Masuk', 60, '1 dus=12 pouch. S.Akhir=15'),
    (27, 'DET013', '2026-11-30', 'Keluar', 55, 'Penjualan Bulan Nov'),
    (28, 'DET014', '2026-11-05', 'Masuk', 60, '1 dus=12 pouch. S.Akhir=12'),
    (29, 'DET014', '2026-11-30', 'Keluar', 60, 'Penjualan Bulan Nov'),
    (30, 'DET015', '2026-11-05', 'Masuk', 60, '1 dus=12 pouch. S.Akhir=14'),
    (31, 'DET015', '2026-11-30', 'Keluar', 58, 'Penjualan Bulan Nov'),
    (32, 'FOD016', '2026-11-05', 'Masuk', 90, '1 dus=40 bungkus. S.Akhir=25'),
    (33, 'FOD016', '2026-11-30', 'Keluar', 90, 'Penjualan Bulan Nov'),
    (34, 'FOD017', '2026-11-05', 'Masuk', 90, '1 dus=40 bungkus. S.Akhir=22'),
    (35, 'FOD017', '2026-11-30', 'Keluar', 88, 'Penjualan Bulan Nov'),
    (36, 'FOD018', '2026-11-05', 'Masuk', 90, '1 ktn=24 btl. S.Akhir=30'),
    (37, 'FOD018', '2026-11-30', 'Keluar', 90, 'Penjualan Bulan Nov'),
    (38, 'FOD019', '2026-11-05', 'Masuk', 90, '1 ktn=24 btl. S.Akhir=30'),
    (39, 'FOD019', '2026-11-30', 'Keluar', 85, 'Penjualan Bulan Nov'),
    (40, 'FOD020', '2026-11-05', 'Masuk', 90, '1 ktn=24 btl. S.Akhir=22'),
    (41, 'FOD020', '2026-11-30', 'Keluar', 88, 'Penjualan Bulan Nov'),
    (42, 'FOD021', '2026-11-05', 'Masuk', 90, '1 ktn=24 kotak. S.Akhir=15'),
    (43, 'FOD021', '2026-11-30', 'Keluar', 90, 'Penjualan Bulan Nov'),
    (44, 'FOD022', '2026-11-05', 'Masuk', 90, 'Masa simpan pendek. S.Akhir=15'),
    (45, 'FOD022', '2026-11-30', 'Keluar', 90, 'Penjualan Bulan Nov'),
    (46, 'FOD023', '2026-11-05', 'Masuk', 90, 'Jual per pcs. S.Akhir=45'),
    (47, 'FOD023', '2026-11-30', 'Keluar', 85, 'Penjualan Bulan Nov'),
    (48, 'FOD024', '2026-11-05', 'Masuk', 90, 'Jual per pcs. S.Akhir=50'),
    (49, 'FOD024', '2026-11-30', 'Keluar', 90, 'Penjualan Bulan Nov'),
    (50, 'FOD025', '2026-11-05', 'Masuk', 90, 'Jual per pcs. S.Akhir=47'),
    (51, 'FOD025', '2026-11-30', 'Keluar', 88, 'Penjualan Bulan Nov'),
    (52, 'FOD026', '2026-11-05', 'Masuk', 90, 'Jual per pcs. S.Akhir=60'),
    (53, 'FOD026', '2026-11-30', 'Keluar', 90, 'Penjualan Bulan Nov'),
    (54, 'FOD027', '2026-11-05', 'Masuk', 90, 'Jual per pcs. S.Akhir=55'),
    (55, 'FOD027', '2026-11-30', 'Keluar', 85, 'Penjualan Bulan Nov'),
    (56, 'FOD028', '2026-11-05', 'Masuk', 90, 'Jual per pcs. S.Akhir=32'),
    (57, 'FOD028', '2026-11-30', 'Keluar', 88, 'Penjualan Bulan Nov'),
    (58, 'FOD029', '2026-11-05', 'Masuk', 90, 'Jual per pouch. S.Akhir=20'),
    (59, 'FOD029', '2026-11-30', 'Keluar', 90, 'Penjualan Bulan Nov'),
    (60, 'FOD030', '2026-11-05', 'Masuk', 90, 'Jual per kaleng. S.Akhir=42'),
    (61, 'FOD030', '2026-11-30', 'Keluar', 88, 'Penjualan Bulan Nov'),
    (62, 'NFD031', '2026-11-05', 'Masuk', 6, '1 dus=40 pack. S.Akhir=7'),
    (63, 'NFD031', '2026-11-30', 'Keluar', 3, 'Penjualan Bulan Nov'),
    (64, 'NFD032', '2026-11-05', 'Masuk', 6, '1 dus=48 tube. S.Akhir=7'),
    (65, 'NFD032', '2026-11-30', 'Keluar', 2, 'Penjualan Bulan Nov'),
    (66, 'NFD033', '2026-11-05', 'Masuk', 6, '1 dus=72 pcs. S.Akhir=5'),
    (67, 'NFD033', '2026-11-30', 'Keluar', 3, 'Penjualan Bulan Nov'),
    (68, 'NFD034', '2026-11-05', 'Masuk', 6, '1 dus=24 pack. S.Akhir=7'),
    (69, 'NFD034', '2026-11-30', 'Keluar', 2, 'Penjualan Bulan Nov'),
    (70, 'NFD035', '2026-11-05', 'Masuk', 6, '1 dus=12 kaleng. S.Akhir=7'),
    (71, 'NFD035', '2026-11-30', 'Keluar', 3, 'Penjualan Bulan Nov'),
    (72, 'NFD036', '2026-11-05', 'Masuk', 6, '1 dus=12 kaleng. S.Akhir=7'),
    (73, 'NFD036', '2026-11-30', 'Keluar', 2, 'Penjualan Bulan Nov'),
    (74, 'NFD037', '2026-11-05', 'Masuk', 6, '1 dus=24 pack. S.Akhir=5'),
    (75, 'NFD037', '2026-11-30', 'Keluar', 3, 'Penjualan Bulan Nov'),
    (76, 'NFD038', '2026-11-05', 'Masuk', 6, '1 dus=24 pack. S.Akhir=7'),
    (77, 'NFD038', '2026-11-30', 'Keluar', 2, 'Penjualan Bulan Nov'),
    (78, 'NFD039', '2026-11-05', 'Masuk', 6, '1 dus=24 box. S.Akhir=7'),
    (79, 'NFD039', '2026-11-30', 'Keluar', 3, 'Penjualan Bulan Nov'),
    (80, 'NFD040', '2026-11-05', 'Masuk', 6, '1 dus=24 botol. S.Akhir=6'),
    (81, 'NFD040', '2026-11-30', 'Keluar', 2, 'Penjualan Bulan Nov'),
    (82, 'SMB041', '2026-11-05', 'Masuk', 25, '1 karung=5kg. S.Akhir=20'),
    (83, 'SMB041', '2026-11-30', 'Keluar', 20, 'Penjualan Bulan Nov'),
    (84, 'SMB042', '2026-11-05', 'Masuk', 25, '1 karung=5kg. S.Akhir=15'),
    (85, 'SMB042', '2026-11-30', 'Keluar', 20, 'Penjualan Bulan Nov'),
    (86, 'SMB043', '2026-11-05', 'Masuk', 25, '1 dus=6 pouch. S.Akhir=17'),
    (87, 'SMB043', '2026-11-30', 'Keluar', 20, 'Penjualan Bulan Nov'),
    (88, 'SMB044', '2026-11-05', 'Masuk', 25, '1 dus=6 pouch. S.Akhir=15'),
    (89, 'SMB044', '2026-11-30', 'Keluar', 20, 'Penjualan Bulan Nov'),
    (90, 'SMB045', '2026-11-05', 'Masuk', 25, '1 dus=24 pcs. S.Akhir=20'),
    (91, 'SMB045', '2026-11-30', 'Keluar', 20, 'Penjualan Bulan Nov'),
    (92, 'SMB046', '2026-11-05', 'Masuk', 25, '1 dus=12 pcs. S.Akhir=13'),
    (93, 'SMB046', '2026-11-30', 'Keluar', 20, 'Penjualan Bulan Nov'),
    (94, 'SMB047', '2026-11-05', 'Masuk', 25, '1 dus=15kg. S.Akhir=15'),
    (95, 'SMB047', '2026-11-30', 'Keluar', 20, 'Penjualan Bulan Nov'),
    (96, 'SMB048', '2026-11-05', 'Masuk', 25, '1 dus=40 pack. S.Akhir=10'),
    (97, 'SMB048', '2026-11-30', 'Keluar', 20, 'Penjualan Bulan Nov'),
    (98, 'SMB049', '2026-11-05', 'Masuk', 25, '1 dus=12 pouch. S.Akhir=11'),
    (99, 'SMB049', '2026-11-30', 'Keluar', 20, 'Penjualan Bulan Nov'),
    (100, 'SMB050', '2026-11-05', 'Masuk', 25, '1 dus=12 btl. S.Akhir=10'),
    (101, 'SMB050', '2026-11-30', 'Keluar', 20, 'Penjualan Bulan Nov'),
]

# Tabel 'Rata Rata' pada sisi kanan Excel (kolom P:R), disimpan apa adanya.
SAKINAH_RATA_RATA = [
    {'jenis': 'Sembako', 'stok_masuk': '25 dus', 'stok_keluar': 'Terjual 20'},
    {'jenis': 'Food', 'stok_masuk': '3 / hari', 'stok_keluar': '3'},
    {'jenis': 'Non Food', 'stok_masuk': '6 dus', 'stok_keluar': '2-3 dus'},
    {'jenis': 'Buah', 'stok_masuk': '4-6 per hari', 'stok_keluar': 'Sehari 2-3'},
    {'jenis': 'Detergen', 'stok_masuk': '2 dus per hari', 'stok_keluar': '2 dus per hari'},
]

# Excel Sakinah Mart tidak memuat data pemasok: daftar dimulai kosong (diisi dari halaman Pemasok).
DEFAULT_SUPPLIERS = []

DEFAULT_SETTINGS = {
    "nama_usaha": "Sakinah Mart",
    "pemilik": "Pemilik Usaha",
    "alamat": "Jl. Contoh No. 1, Kota Anda",
    "telepon": "08xx-xxxx-xxxx",
    "tanggal_mulai": "",
    "lead_time": 3,
    "target_cover": 7,
    "window_analisis": 14,
    "slow_days": 7,
    "kategori": list(DEFAULT_CATEGORIES),
    "satuan": list(DEFAULT_UNITS),
    "auto_backup": True,
    "backup_keep": 7,
    "izinkan_tanggal_depan": False,
    "dataset_id": SAKINAH_DATASET_ID,
}


# ==============================================================================
#  PENYIMPANAN DATA & LOGIKA BISNIS
# ==============================================================================
class StockError(ValueError):
    """Dilempar saat sebuah perubahan membuat saldo stok menjadi negatif."""


def default_users():
    return [
        {"username": "admin", "nama": "Administrator", "role": "Admin",
         "password_hash": hash_pw(DEFAULT_PASSWORD), "aktif": True, "dibuat": now_str(),
         "terakhir_masuk": ""},
        {"username": "staf", "nama": "Staf Gudang", "role": "Staf",
         "password_hash": hash_pw(DEFAULT_STAF_PASSWORD), "aktif": True, "dibuat": now_str(),
         "terakhir_masuk": ""},
    ]


def normalize_product(p):
    defaults = {"kode": "", "nama": "", "kategori": "Food", "subkategori": "", "konversi": "",
                "satuan": "pcs", "stok_awal": 0, "stok_min": 0, "harga": 0, "hpp": 0, "lokasi": "",
                "supplier": "", "catatan": "", "aktif": True, "dibuat": now_str()}
    for key, value in defaults.items():
        p.setdefault(key, value)
    return p


def _norm_header(text):
    return "".join(ch for ch in str(text).lower() if ch.isalnum())


PRODUCT_HEADERS = {
    "kode": "kode", "kodebarang": "kode", "nama": "nama", "namabarang": "nama",
    "namaproduk": "nama", "namabarangproduk": "nama", "kategori": "kategori",
    "satuan": "satuan", "stokawal": "stok_awal", "stokminimum": "stok_min",
    "stokmin": "stok_min", "hargaperunit": "harga", "harga": "harga", "hpp": "hpp",
    "subkategori": "subkategori", "kategoriturunan": "subkategori", "konversi": "konversi",
    "hargapokok": "hpp", "lokasi": "lokasi", "rak": "lokasi", "catatan": "catatan",
}
TRX_HEADERS = {
    "tanggal": "tanggal", "tanggaltransaksi": "tanggal", "kode": "kode",
    "kodebarang": "kode", "jenis": "jenis", "jenistransaksi": "jenis",
    "jumlah": "jumlah", "jumlahtransaksi": "jumlah", "keterangan": "alasan",
    "alasan": "alasan", "catatan": "catatan",
}


def read_csv_rows(path, header_map):
    """Baca CSV (koma/titik koma/tab) dan petakan judul kolom ke kunci internal."""
    with open(path, "r", encoding="utf-8-sig", newline="") as fh:
        sample = fh.read(4096)
        fh.seek(0)
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
        except csv.Error:
            dialect = csv.excel
        reader = csv.reader(fh, dialect)
        rows = list(reader)
    if not rows:
        return []
    keys = [header_map.get(_norm_header(h)) for h in rows[0]]
    out = []
    for raw in rows[1:]:
        if not any(str(c).strip() for c in raw):
            continue
        item = {}
        for key, cell in zip(keys, raw):
            if key:
                item[key] = str(cell).strip()
        out.append(item)
    return out

class Store:
    """Menyimpan barang, transaksi, opname, pesanan, pengguna, dan pengaturan (JSON)."""

    LOG_LIMIT = 3000

    def __init__(self, path=DATA_FILE):
        self.path = path
        self.settings = copy.deepcopy(DEFAULT_SETTINGS)
        self.users = []
        self.products = {}
        self.suppliers = []
        self.transactions = []
        self.opnames = []
        self.orders = []
        self.logs = []
        self.counter = {}
        self._dirty = True
        self._stock, self._in, self._out = {}, {}, {}
        self.load()

    # ---------- penyimpanan ----------
    @staticmethod
    def _read_json(path, keep_copy_on_error=False):
        if not os.path.exists(path):
            return None
        try:
            with open(path, "r", encoding="utf-8") as fh:
                return json.load(fh)
        except (OSError, ValueError):
            if keep_copy_on_error:
                try:
                    shutil.copyfile(path, path + ".rusak")
                except OSError:
                    pass
            return None

    def load(self):
        """Muat database. Data resmi Sakinah Mart dibuat SEKALI dari Excel (tertanam) bila belum ada;
        berkas lama tanpa penanda dataset dicadangkan lebih dulu, tidak dicampur dengan data Sakinah Mart."""
        data = self._read_json(self.path, keep_copy_on_error=True)
        if data and isinstance(data, dict) and "products" in data:
            self.apply_data(data)
            if (data.get("settings") or {}).get("dataset_id") != SAKINAH_DATASET_ID:
                self.migrate_legacy(data, self.path)
            return
        legacy = None
        if os.path.abspath(self.path) == os.path.abspath(DATA_FILE):
            legacy = self._read_json(LEGACY_DATA_FILE)
            if not (isinstance(legacy, dict) and "products" in legacy):
                legacy = None
        if legacy:
            self.migrate_legacy(legacy, LEGACY_DATA_FILE)
        else:
            self.seed_all()
            self.save()

    def migrate_legacy(self, legacy, source_path):
        """Cadangkan data lama (mis. Sakinah Mart), lalu isi database dengan data Sakinah Mart.
        Hanya akun pengguna aplikasi yang dibawa agar login tidak berubah; barang/transaksi lama tidak dicampur."""
        backup = None
        try:
            os.makedirs(BACKUP_DIR, exist_ok=True)
            backup = os.path.join(BACKUP_DIR, "pra_migrasi_sakinah_" +
                                  dt.datetime.now().strftime("%Y%m%d_%H%M%S") + "_" + os.path.basename(source_path))
            if not backup.lower().endswith(".json"):
                backup += ".json"
            shutil.copyfile(source_path, backup)
        except OSError:
            backup = None
        users = legacy.get("users") if isinstance(legacy, dict) else None
        self._legacy_users = users if isinstance(users, list) and users else None
        self.seed_all()
        self._legacy_users = None
        self.log_event("sistem", "Migrasi data Sakinah Mart",
                       "Data lama %s dicadangkan%s lalu diganti data Excel Sakinah Mart (%d barang, %d transaksi)" % (
                           os.path.basename(source_path), (" ke " + os.path.basename(backup)) if backup else
                           " (pencadangan gagal)", len(self.products), len(self.transactions)))
        self.save()

    def apply_data(self, data):
        self.settings = copy.deepcopy(DEFAULT_SETTINGS)
        self.settings.update(data.get("settings", {}))
        self.users = data.get("users") or default_users()
        prods = data.get("products", [])
        if isinstance(prods, dict):
            prods = list(prods.values())
        self.products = {p["kode"]: normalize_product(p) for p in prods}
        self.suppliers = data.get("suppliers", [])
        self.transactions = data.get("transactions", [])
        self.opnames = data.get("opnames", [])
        self.orders = data.get("orders", [])
        self.logs = data.get("logs", [])
        self.counter = data.get("counter", {})
        if not self.settings.get("tanggal_mulai"):
            self.settings["tanggal_mulai"] = self.guess_start().isoformat()
        self._dirty = True

    def to_dict(self):
        return {"settings": self.settings, "users": self.users,
                "products": list(self.products.values()), "suppliers": self.suppliers,
                "transactions": self.transactions, "opnames": self.opnames,
                "orders": self.orders, "logs": self.logs, "counter": self.counter,
                "versi": APP_VERSION, "disimpan": now_str()}

    def save(self, path=None):
        target = path or self.path
        tmp = target + ".tmp"
        try:
            with open(tmp, "w", encoding="utf-8") as fh:
                json.dump(self.to_dict(), fh, ensure_ascii=False, indent=1)
            os.replace(tmp, target)
            return True
        except OSError:
            return False

    def import_file(self, path):
        try:
            with open(path, "r", encoding="utf-8") as fh:
                data = json.load(fh)
            if not isinstance(data, dict) or "products" not in data:
                return False
        except (OSError, ValueError):
            return False
        self.apply_data(data)
        self.save()
        return True

    def auto_backup(self):
        """Salin file data ke folder backup, simpan N salinan terakhir."""
        if not self.settings.get("auto_backup", True) or not os.path.exists(self.path):
            return None
        try:
            os.makedirs(BACKUP_DIR, exist_ok=True)
            name = "inventori_" + dt.datetime.now().strftime("%Y%m%d_%H%M%S") + ".json"
            target = os.path.join(BACKUP_DIR, name)
            shutil.copyfile(self.path, target)
            files = sorted(f for f in os.listdir(BACKUP_DIR)
                           if f.startswith("inventori_") and f.endswith(".json"))
            keep = max(1, int(self.settings.get("backup_keep", 7)))
            for old in files[:-keep]:
                try:
                    os.remove(os.path.join(BACKUP_DIR, old))
                except OSError:
                    pass
            return target
        except OSError:
            return None

    def list_backups(self):
        if not os.path.isdir(BACKUP_DIR):
            return []
        files = sorted((f for f in os.listdir(BACKUP_DIR) if f.endswith(".json")), reverse=True)
        out = []
        for f in files:
            full = os.path.join(BACKUP_DIR, f)
            try:
                out.append((f, full, os.path.getsize(full),
                            dt.datetime.fromtimestamp(os.path.getmtime(full)).strftime("%Y-%m-%d %H:%M")))
            except OSError:
                continue
        return out

    # ---------- log aktivitas ----------
    def log_event(self, user, aksi, detail=""):
        self.logs.append({"waktu": now_str(), "user": user or "-", "aksi": aksi, "detail": detail})
        if len(self.logs) > self.LOG_LIMIT:
            del self.logs[:len(self.logs) - self.LOG_LIMIT]

    # ---------- pengguna ----------
    def find_user(self, username):
        key = (username or "").strip().lower()
        for u in self.users:
            if u["username"].lower() == key:
                return u
        return None

    def authenticate(self, username, password):
        u = self.find_user(username)
        if u and u.get("aktif", True) and u["password_hash"] == hash_pw(password):
            u["terakhir_masuk"] = now_str()
            self.log_event(u["username"], "Masuk", "Login berhasil")
            self.save()
            return u
        self.log_event((username or "?").strip() or "?", "Gagal masuk", "Nama pengguna atau sandi salah")
        return None

    def admin_count(self, exclude=None):
        return sum(1 for u in self.users if u["role"] == "Admin" and u.get("aktif", True)
                   and u["username"] != exclude)

    def add_user(self, data, actor):
        username = data["username"].strip().lower()
        if len(username) < 3 or not re.match(r"^[a-z0-9_.-]+$", username):
            raise ValueError("Nama pengguna minimal 3 karakter (huruf kecil, angka, _ . -).")
        if self.find_user(username):
            raise ValueError("Nama pengguna sudah dipakai.")
        if len(data["password"]) < 6:
            raise ValueError("Kata sandi minimal 6 karakter.")
        self.users.append({"username": username, "nama": data["nama"].strip() or username,
                           "role": data["role"], "password_hash": hash_pw(data["password"]),
                           "aktif": True, "dibuat": now_str(), "terakhir_masuk": ""})
        self.log_event(actor, "Tambah pengguna", username)
        self.save()

    def update_user(self, username, data, actor):
        u = self.find_user(username)
        if not u:
            raise ValueError("Pengguna tidak ditemukan.")
        new_role = data.get("role", u["role"])
        new_aktif = data.get("aktif", u.get("aktif", True))
        if u["role"] == "Admin" and (new_role != "Admin" or not new_aktif) and self.admin_count(username) == 0:
            raise ValueError("Harus ada minimal satu Admin aktif.")
        u["nama"] = data.get("nama", u["nama"]).strip() or u["username"]
        u["role"], u["aktif"] = new_role, new_aktif
        self.log_event(actor, "Ubah pengguna", username)
        self.save()

    def delete_user(self, username, actor):
        u = self.find_user(username)
        if not u:
            return
        if username.lower() == (actor or "").lower():
            raise ValueError("Tidak bisa menghapus akun yang sedang dipakai.")
        if u["role"] == "Admin" and self.admin_count(username) == 0:
            raise ValueError("Harus ada minimal satu Admin aktif.")
        self.users.remove(u)
        self.log_event(actor, "Hapus pengguna", username)
        self.save()

    def set_password(self, username, new_password, actor):
        u = self.find_user(username)
        if not u:
            raise ValueError("Pengguna tidak ditemukan.")
        if len(new_password) < 6:
            raise ValueError("Kata sandi minimal 6 karakter.")
        u["password_hash"] = hash_pw(new_password)
        self.log_event(actor, "Ganti sandi", username)
        self.save()

    # ---------- barang ----------
    def sorted_products(self, active_only=False):
        order = list(self.settings.get("kategori", DEFAULT_CATEGORIES))

        def key(p):
            k = order.index(p["kategori"]) if p["kategori"] in order else len(order)
            return (k, p["kategori"], p["kode"])

        items = [p for p in self.products.values() if (p.get("aktif", True) or not active_only)]
        return sorted(items, key=key)

    def categories(self):
        seen = list(self.settings.get("kategori", DEFAULT_CATEGORIES))
        for p in self.products.values():
            if p["kategori"] not in seen:
                seen.append(p["kategori"])
        return seen

    def subcategories(self):
        seen = []
        for p in self.sorted_products():
            sub = (p.get("subkategori") or "").strip()
            if sub and sub not in seen:
                seen.append(sub)
        return seen

    def units(self):
        seen = list(self.settings.get("satuan", DEFAULT_UNITS))
        for p in self.products.values():
            if p["satuan"] not in seen:
                seen.append(p["satuan"])
        return seen

    def next_code(self, kategori):
        prefix = KODE_PREFIX.get(kategori, "BR")
        nums = [parse_int(k[len(prefix):]) for k in self.products if k.startswith(prefix)]
        return f"{prefix}{(max(nums) if nums else 0) + 1:03d}"

    def has_history(self, kode):
        return any(t["kode"] == kode for t in self.transactions)

    def add_product(self, data, user=""):
        kode = (data.get("kode") or "").strip().upper()
        if not kode:
            kode = self.next_code(data.get("kategori", "Food"))
        if kode in self.products:
            raise ValueError(f"Kode {kode} sudah dipakai.")
        p = normalize_product(dict(data))
        p["kode"] = kode
        self.products[kode] = p
        self._dirty = True
        self.log_event(user, "Tambah barang", f"{kode} - {p['nama']}")
        self.save()
        return p

    def update_product(self, kode, data, user=""):
        p = self.products[kode]
        old = dict(p)
        p.update(data)
        p["kode"] = kode
        if int(p["stok_awal"]) != int(old["stok_awal"]):
            bad = self.check_ledger(kode)
            if bad:
                p.clear()
                p.update(old)
                raise StockError(f"Stok awal tersebut membuat saldo negatif pada {bad[0]} "
                                 f"(saldo {bad[1]}).")
        self._dirty = True
        self.log_event(user, "Ubah barang", f"{kode} - {p['nama']}")
        self.save()

    def delete_product(self, kode, user=""):
        if self.has_history(kode):
            raise ValueError("Barang sudah memiliki riwayat transaksi. Nonaktifkan saja agar "
                             "data historis tetap utuh.")
        p = self.products.pop(kode, None)
        if p:
            self._dirty = True
            self.log_event(user, "Hapus barang", f"{kode} - {p['nama']}")
            self.save()

    def set_product_active(self, kode, flag, user=""):
        self.products[kode]["aktif"] = flag
        self.log_event(user, "Aktifkan barang" if flag else "Nonaktifkan barang", kode)
        self.save()

    def product_label(self, kode):
        p = self.products.get(kode)
        return f"{kode} - {p['nama']}" if p else kode

    def product_choices(self, active_only=True):
        return [f"{p['kode']} - {p['nama']}" for p in self.sorted_products(active_only)]

    @staticmethod
    def kode_from_choice(text):
        return str(text).split(" - ")[0].strip().upper()

    # ---------- pemasok ----------
    def supplier_names(self):
        return [s["nama"] for s in self.suppliers if s.get("aktif", True)]

    def find_supplier(self, sid):
        for s in self.suppliers:
            if s["id"] == sid:
                return s
        return None

    def next_supplier_id(self):
        nums = [parse_int(s["id"]) for s in self.suppliers]
        return f"S{(max(nums) if nums else 0) + 1:02d}"

    def add_supplier(self, data, user=""):
        s = {"id": self.next_supplier_id(), "aktif": True}
        s.update(data)
        self.suppliers.append(s)
        self.log_event(user, "Tambah pemasok", s["nama"])
        self.save()
        return s

    def update_supplier(self, sid, data, user=""):
        s = self.find_supplier(sid)
        if s:
            s.update(data)
            self.log_event(user, "Ubah pemasok", s["nama"])
            self.save()

    def delete_supplier(self, sid, user=""):
        s = self.find_supplier(sid)
        if not s:
            return
        used = any(t.get("supplier") == s["nama"] for t in self.transactions) or \
            any(o.get("supplier") == s["nama"] for o in self.orders)
        if used:
            raise ValueError("Pemasok dipakai pada transaksi/pesanan. Nonaktifkan saja.")
        self.suppliers.remove(s)
        self.log_event(user, "Hapus pemasok", s["nama"])
        self.save()

    # ---------- saldo stok ----------
    def _rebuild(self):
        stock = {k: int(p["stok_awal"]) for k, p in self.products.items()}
        masuk, keluar = defaultdict(int), defaultdict(int)
        for t in self.transactions:
            if t["status"] != "Aktif":
                continue
            k = t["kode"]
            if t["jenis"] == "Masuk":
                masuk[k] += t["jumlah"]
                stock[k] = stock.get(k, 0) + t["jumlah"]
            else:
                keluar[k] += t["jumlah"]
                stock[k] = stock.get(k, 0) - t["jumlah"]
        self._stock, self._in, self._out = stock, masuk, keluar
        dates = [t["tanggal"] for t in self.transactions if t["status"] == "Aktif"]
        _ASOF["date"] = parse_date(max(dates)) if dates else None
        self._dirty = False

    def invalidate(self):
        self._dirty = True

    def stock_of(self, kode):
        if self._dirty:
            self._rebuild()
        return self._stock.get(kode, 0)

    def total_in(self, kode):
        if self._dirty:
            self._rebuild()
        return self._in.get(kode, 0)

    def total_out(self, kode):
        if self._dirty:
            self._rebuild()
        return self._out.get(kode, 0)

    def stock_on(self, kode, tanggal_iso):
        """Saldo pada akhir tanggal tertentu."""
        p = self.products.get(kode)
        bal = int(p["stok_awal"]) if p else 0
        for t in self.transactions:
            if t["kode"] == kode and t["status"] == "Aktif" and t["tanggal"] <= tanggal_iso:
                bal += t["jumlah"] if t["jenis"] == "Masuk" else -t["jumlah"]
        return bal

    def status_of(self, kode):
        p = self.products[kode]
        if not p.get("aktif", True):
            return "Nonaktif"
        return stock_status(self.stock_of(kode), p["stok_min"])

    def check_ledger(self, kode, extra=(), skip_ids=()):
        """Simulasikan buku besar satu barang. Kembalikan (tanggal, saldo) pertama yang
        negatif, atau None bila seluruh saldo aman."""
        p = self.products.get(kode)
        bal = int(p["stok_awal"]) if p else 0
        rows = [t for t in self.transactions
                if t["kode"] == kode and t["status"] == "Aktif" and t["id"] not in skip_ids]
        rows += [e for e in extra if e["kode"] == kode]
        rows.sort(key=trx_key)
        for t in rows:
            bal += t["jumlah"] if t["jenis"] == "Masuk" else -t["jumlah"]
            if bal < 0:
                return t["tanggal"], bal
        return None

    def ledger(self, kode, start=None, end=None):
        """Kartu stok. Kembalikan (saldo_awal_periode, baris) dengan saldo berjalan."""
        p = self.products.get(kode)
        bal = int(p["stok_awal"]) if p else 0
        s = start.isoformat() if start else ""
        e = end.isoformat() if end else "9999-12-31"
        rows = sorted((t for t in self.transactions if t["kode"] == kode and t["status"] == "Aktif"),
                      key=trx_key)
        opening, out = None, []
        for t in rows:
            if t["tanggal"] < s:
                bal += t["jumlah"] if t["jenis"] == "Masuk" else -t["jumlah"]
                continue
            if opening is None:
                opening = bal
            if t["tanggal"] > e:
                break
            bal += t["jumlah"] if t["jenis"] == "Masuk" else -t["jumlah"]
            out.append({"trx": t, "saldo": bal})
        if opening is None:
            opening = bal
        return opening, out

    # ---------- transaksi ----------
    def next_id(self, prefix, tanggal_iso, width=4):
        key = prefix + tanggal_iso.replace("-", "")
        n = self.counter.get(key, 0) + 1
        self.counter[key] = n
        return f"{prefix}-{tanggal_iso.replace('-', '')}-{n:0{width}d}"

    def peek_next_trx_id(self, tanggal_iso):
        key = "TRX" + tanggal_iso.replace("-", "")
        return f"TRX-{tanggal_iso.replace('-', '')}-{self.counter.get(key, 0) + 1:04d}"

    def add_transactions(self, lines, tanggal, jenis, alasan, catatan="", supplier="", user="",
                         ref="", demo=False, persist=True, check=True, waktu=None, silent=False):
        if jenis not in JENIS_TRX:
            raise ValueError("Jenis transaksi harus Masuk atau Keluar.")
        if not lines:
            raise ValueError("Belum ada barang pada transaksi.")
        waktu = waktu or now_str()
        per = defaultdict(int)
        for ln in lines:
            kode, qty = ln["kode"], int(ln["jumlah"])
            if kode not in self.products:
                raise ValueError(f"Kode barang {kode} tidak ditemukan.")
            if qty <= 0:
                raise ValueError(f"Jumlah {kode} harus lebih dari 0.")
            per[kode] += qty
        if check and jenis == "Keluar":
            for kode, qty in per.items():
                extra = [{"kode": kode, "jenis": "Keluar", "jumlah": qty, "tanggal": tanggal,
                          "waktu": waktu, "id": "~baru"}]
                bad = self.check_ledger(kode, extra)
                if bad:
                    raise StockError(f"Stok {self.products[kode]['nama']} tidak cukup "
                                     f"(saldo menjadi {bad[1]} pada {bad[0]}).")
        created = []
        for ln in lines:
            p = self.products[ln["kode"]]
            t = {"id": self.next_id("TRX", tanggal), "tanggal": tanggal, "waktu": waktu,
                 "kode": p["kode"], "nama": p["nama"], "satuan": p["satuan"], "jenis": jenis,
                 "jumlah": int(ln["jumlah"]), "harga": int(ln.get("harga", p["harga"])),
                 "alasan": alasan, "catatan": catatan, "supplier": supplier, "ref": ref,
                 "user": user, "status": "Aktif", "demo": demo, "edit_count": 0}
            self.transactions.append(t)
            created.append(t)
        self._dirty = True
        if not silent:
            total = sum(c["jumlah"] for c in created)
            self.log_event(user, f"Transaksi {jenis}",
                           f"{len(created)} baris, {total} unit ({alasan}) {tanggal}")
        if persist:
            self.save()
        return created

    def find_transaction(self, trx_id):
        for t in self.transactions:
            if t["id"] == trx_id:
                return t
        return None

    def update_transaction(self, trx_id, user="", **changes):
        t = self.find_transaction(trx_id)
        if not t or t["status"] != "Aktif":
            raise ValueError("Transaksi tidak ditemukan atau sudah dibatalkan.")
        new = dict(t)
        new.update(changes)
        if int(new["jumlah"]) <= 0:
            raise ValueError("Jumlah harus lebih dari 0.")
        new["jumlah"] = int(new["jumlah"])
        bad = self.check_ledger(t["kode"], [new], skip_ids={t["id"]})
        if bad:
            raise StockError(f"Perubahan membuat saldo negatif pada {bad[0]} (saldo {bad[1]}).")
        t.update(changes)
        t["jumlah"] = int(t["jumlah"])
        t["edit_count"] = t.get("edit_count", 0) + 1
        t["diubah"] = now_str()
        self._dirty = True
        self.log_event(user, "Ubah transaksi", f"{trx_id} {t['kode']} {t['jenis']} {t['jumlah']}")
        self.save()
        return t

    def void_transaction(self, trx_id, user="", alasan=""):
        t = self.find_transaction(trx_id)
        if not t or t["status"] != "Aktif":
            return False, "Transaksi tidak ditemukan atau sudah dibatalkan."
        bad = self.check_ledger(t["kode"], skip_ids={t["id"]})
        if bad:
            return False, (f"Pembatalan membuat saldo {t['nama']} negatif pada {bad[0]} "
                           f"(saldo {bad[1]}). Batalkan transaksi keluar terkait lebih dulu.")
        t["status"] = "Dibatalkan"
        t["dibatalkan_oleh"] = user
        t["dibatalkan_waktu"] = now_str()
        t["alasan_batal"] = alasan
        self._dirty = True
        self.log_event(user, "Batalkan transaksi", f"{trx_id} {t['kode']} {t['jenis']} {t['jumlah']}"
                       + (f" - {alasan}" if alasan else ""))
        self.save()
        return True, "Transaksi dibatalkan, saldo stok dikoreksi."

    def trx_in_range(self, start=None, end=None, status="Aktif", jenis=None, kode=None):
        s = start.isoformat() if start else ""
        e = end.isoformat() if end else "9999-12-31"
        out = []
        for t in self.transactions:
            if t["tanggal"] < s or t["tanggal"] > e:
                continue
            if status and t["status"] != status:
                continue
            if jenis and t["jenis"] != jenis:
                continue
            if kode and t["kode"] != kode:
                continue
            out.append(t)
        return out

    # ---------- periode observasi ----------
    def guess_start(self):
        dates = [t["tanggal"] for t in self.transactions]
        if dates:
            d = parse_date(min(dates))
            if d:
                return d
        return dt.date.today()

    def observation_start(self):
        d = parse_date(self.settings.get("tanggal_mulai"))
        return d or self.guess_start()

    def observation_day(self, d):
        """Nomor hari observasi (Hari ke-1 = tanggal mulai)."""
        if isinstance(d, str):
            d = parse_date(d)
        if not d:
            return 0
        return (d - self.observation_start()).days + 1

    def observation_elapsed(self):
        return max(1, self.observation_day(ref_today()))

    def date_from_any(self, text):
        """Terima tanggal biasa atau 'Hari ke-N' relatif terhadap tanggal mulai observasi."""
        m = re.match(r"^\s*hari\s*ke\s*-?\s*(\d+)\s*$", str(text).lower())
        if m:
            return self.observation_start() + dt.timedelta(days=int(m.group(1)) - 1)
        return parse_date(text)

    # ---------- analitik dasar ----------
    def inventory_value(self, use_hpp=False, active_only=True):
        total = 0
        for p in self.products.values():
            if active_only and not p.get("aktif", True):
                continue
            total += self.stock_of(p["kode"]) * (p["hpp"] if use_hpp else p["harga"])
        return total

    def status_counts(self):
        counts = {"Habis": 0, "Menipis": 0, "Waspada": 0, "Aman": 0}
        for p in self.products.values():
            if p.get("aktif", True):
                counts[stock_status(self.stock_of(p["kode"]), p["stok_min"])] += 1
        return counts

    def low_stock(self):
        out = [p for p in self.products.values()
               if p.get("aktif", True) and self.stock_of(p["kode"]) <= p["stok_min"]]
        return sorted(out, key=lambda p: (self.stock_of(p["kode"]) - p["stok_min"], p["kode"]))

    def movement(self, start=None, end=None):
        """Rekap per barang untuk periode: awal, masuk, keluar, akhir."""
        s = start.isoformat() if start else ""
        e = end.isoformat() if end else "9999-12-31"
        rows = {k: {"kode": k, "awal": int(p["stok_awal"]), "masuk": 0, "keluar": 0}
                for k, p in self.products.items()}
        for t in self.transactions:
            if t["status"] != "Aktif" or t["kode"] not in rows or t["tanggal"] > e:
                continue
            sign = 1 if t["jenis"] == "Masuk" else -1
            if t["tanggal"] < s:
                rows[t["kode"]]["awal"] += sign * t["jumlah"]
            elif sign > 0:
                rows[t["kode"]]["masuk"] += t["jumlah"]
            else:
                rows[t["kode"]]["keluar"] += t["jumlah"]
        for r in rows.values():
            r["akhir"] = r["awal"] + r["masuk"] - r["keluar"]
        return rows

    @staticmethod
    def summarize(trxs):
        masuk = [t for t in trxs if t["jenis"] == "Masuk"]
        keluar = [t for t in trxs if t["jenis"] == "Keluar"]
        return {
            "count": len(trxs), "masuk_trx": len(masuk), "keluar_trx": len(keluar),
            "masuk_qty": sum(t["jumlah"] for t in masuk),
            "keluar_qty": sum(t["jumlah"] for t in keluar),
            "masuk_nilai": sum(t["jumlah"] * t["harga"] for t in masuk),
            "keluar_nilai": sum(t["jumlah"] * t["harga"] for t in keluar),
            "net_qty": sum(t["jumlah"] for t in masuk) - sum(t["jumlah"] for t in keluar),
        }

    def range_series(self, start, end, kode=None):
        by_day = defaultdict(lambda: [0, 0, 0, 0])
        for t in self.trx_in_range(start, end, kode=kode):
            d = parse_date(t["tanggal"])
            row = by_day[d]
            if t["jenis"] == "Masuk":
                row[0] += t["jumlah"]
                row[2] += t["jumlah"] * t["harga"]
            else:
                row[1] += t["jumlah"]
                row[3] += t["jumlah"] * t["harga"]
        rows = []
        d = start
        while d <= end:
            r = by_day[d]
            rows.append((d, r[0], r[1], r[2], r[3]))
            d += dt.timedelta(days=1)
        return rows

    def daily_series(self, days=7, end=None, kode=None):
        end = end or ref_today()
        return self.range_series(end - dt.timedelta(days=days - 1), end, kode)

    def out_by_product(self, start=None, end=None, demand_only=False):
        agg = defaultdict(lambda: [0, 0])
        for t in self.trx_in_range(start, end, jenis="Keluar"):
            if demand_only and t["alasan"] not in ALASAN_PERMINTAAN:
                continue
            agg[t["kode"]][0] += t["jumlah"]
            agg[t["kode"]][1] += t["jumlah"] * t["harga"]
        return {k: (v[0], v[1]) for k, v in agg.items()}

    @staticmethod
    def reason_totals(trxs):
        agg = {}
        for t in trxs:
            row = agg.setdefault((t["jenis"], t["alasan"]), [0, 0, 0])
            row[0] += 1
            row[1] += t["jumlah"]
            row[2] += t["jumlah"] * t["harga"]
        return agg

    @staticmethod
    def supplier_totals(trxs):
        agg = {}
        for t in trxs:
            if t["jenis"] != "Masuk":
                continue
            name = t.get("supplier") or "(tanpa pemasok)"
            row = agg.setdefault(name, [0, 0, 0])
            row[0] += 1
            row[1] += t["jumlah"]
            row[2] += t["jumlah"] * t["harga"]
        return agg

    # ---------- analitik lanjutan ----------
    def abc_analysis(self, start=None, end=None):
        usage = self.out_by_product(start, end, demand_only=True)
        rows = []
        for p in self.products.values():
            qty, nilai = usage.get(p["kode"], (0, 0))
            rows.append({"kode": p["kode"], "nama": p["nama"], "qty": qty, "nilai": nilai})
        rows.sort(key=lambda r: (-r["nilai"], r["kode"]))
        total = sum(r["nilai"] for r in rows) or 1
        cum = 0.0
        for r in rows:
            r["persen"] = r["nilai"] / total * 100
            cum += r["persen"]
            r["kum"] = cum
            if r["nilai"] <= 0:
                r["kelas"] = "C"
            elif cum - r["persen"] < 80:
                r["kelas"] = "A"
            elif cum - r["persen"] < 95:
                r["kelas"] = "B"
            else:
                r["kelas"] = "C"
        return rows

    def window_usage(self, window=None):
        """Rata-rata permintaan harian per barang pada N hari terakhir."""
        window = int(window or self.settings.get("window_analisis", 14))
        today = ref_today()
        days = max(1, min(window, self.observation_elapsed()))
        usage = self.out_by_product(today - dt.timedelta(days=days - 1), today, demand_only=True)
        return {k: v[0] / days for k, v in usage.items()}, days

    def reorder_table(self):
        avg_map, days = self.window_usage()
        lead = int(self.settings.get("lead_time", 3))
        cover = int(self.settings.get("target_cover", 7))
        rows = []
        for p in self.sorted_products(active_only=True):
            k = p["kode"]
            stok = self.stock_of(k)
            avg = avg_map.get(k, 0.0)
            rop = ceil_int(avg * lead) + p["stok_min"]
            target = ceil_int(avg * (lead + cover)) + p["stok_min"]
            if stok <= p["stok_min"]:
                status = "Kritis"
            elif stok <= rop:
                status = "Perlu pesan"
            else:
                status = "Aman"
            saran = max(0, target - stok) if status != "Aman" else 0
            rows.append({"kode": k, "nama": p["nama"], "satuan": p["satuan"], "stok": stok,
                         "minimum": p["stok_min"], "avg": avg,
                         "cover": (stok / avg) if avg > 0 else None, "rop": rop,
                         "target": target, "status": status, "saran": saran,
                         "supplier": p.get("supplier", ""), "harga": p["harga"], "hpp": p["hpp"]})
        return rows

    def turnover_table(self, start=None, end=None):
        start = start or self.observation_start()
        end = end or ref_today()
        days = max(1, (end - start).days + 1)
        mv = self.movement(start, end)
        usage = self.out_by_product(start, end)
        rows = []
        for p in self.sorted_products(active_only=True):
            m = mv[p["kode"]]
            avg_stok = (m["awal"] + m["akhir"]) / 2.0
            keluar = usage.get(p["kode"], (0, 0))[0]
            turn = safe_div(keluar, avg_stok)
            doi = safe_div(days, turn, None) if turn else None
            rows.append({"kode": p["kode"], "nama": p["nama"], "awal": m["awal"], "akhir": m["akhir"],
                         "avg_stok": avg_stok, "keluar": keluar, "turnover": turn, "doi": doi,
                         "days": days})
        return rows

    def slow_moving(self, days=None):
        days = int(days or self.settings.get("slow_days", 7))
        today = ref_today()
        last = {}
        for t in self.transactions:
            if t["status"] == "Aktif" and t["jenis"] == "Keluar" and t["alasan"] == "Penjualan":
                d = parse_date(t["tanggal"])
                if d and (t["kode"] not in last or d > last[t["kode"]]):
                    last[t["kode"]] = d
        rows = []
        for p in self.sorted_products(active_only=True):
            d = last.get(p["kode"])
            since = (today - d).days if d else None
            stok = self.stock_of(p["kode"])
            if (since is None or since >= days) and stok > 0:
                rows.append({"kode": p["kode"], "nama": p["nama"], "stok": stok, "terakhir": d,
                             "since": since, "nilai": stok * p["harga"]})
        rows.sort(key=lambda r: (-(r["since"] if r["since"] is not None else 9999), r["kode"]))
        return rows

    def forecast_table(self, horizon=7, window=7):
        avg_map, days = self.window_usage(window)
        rows = []
        for p in self.sorted_products(active_only=True):
            avg = avg_map.get(p["kode"], 0.0)
            stok = self.stock_of(p["kode"])
            need = ceil_int(avg * horizon)
            rows.append({"kode": p["kode"], "nama": p["nama"], "avg": avg, "need": need,
                         "stok": stok, "gap": max(0, need - stok),
                         "habis_hari": (stok / avg) if avg > 0 else None})
        return rows

    def total_series_ma(self, days=28, window=7):
        """Seri total keluar harian + rata-rata bergerak."""
        rows = self.daily_series(days)
        out = [r[2] for r in rows]
        ma = []
        for i in range(len(out)):
            seg = out[max(0, i - window + 1):i + 1]
            ma.append(sum(seg) / len(seg))
        return rows, out, ma

    # ---------- stock opname ----------
    def create_opname(self, tanggal, user, catatan, items, status="Draft", oid=None):
        o = {"id": oid or self.next_id("OPN", tanggal, 3), "tanggal": tanggal, "waktu": now_str(),
             "user": user, "catatan": catatan, "items": items, "status": status}
        self.opnames.append(o)
        self.log_event(user, "Simpan opname", f"{o['id']} ({status}), {len(items)} barang")
        self.save()
        return o

    def find_opname(self, oid):
        for o in self.opnames:
            if o["id"] == oid:
                return o
        return None

    def apply_opname(self, oid, user):
        o = self.find_opname(oid)
        if not o or o["status"] == "Diterapkan":
            raise ValueError("Opname tidak ditemukan atau sudah diterapkan.")
        masuk_lines, keluar_lines = [], []
        for it in o["items"]:
            if it.get("fisik") in (None, ""):
                continue
            sistem = self.stock_on(it["kode"], o["tanggal"])
            it["sistem"] = sistem
            it["selisih"] = int(it["fisik"]) - sistem
            if it["selisih"] > 0:
                masuk_lines.append({"kode": it["kode"], "jumlah": it["selisih"]})
            elif it["selisih"] < 0:
                keluar_lines.append({"kode": it["kode"], "jumlah": -it["selisih"]})
        waktu = now_str()
        # keluar diperiksa lebih dulu agar kegagalan tidak meninggalkan data setengah jadi
        if keluar_lines:
            self.add_transactions(keluar_lines, o["tanggal"], "Keluar", "Penyesuaian opname",
                                  catatan=f"Selisih opname {oid}", user=user, ref=oid,
                                  persist=False, waktu=waktu, silent=True)
        if masuk_lines:
            self.add_transactions(masuk_lines, o["tanggal"], "Masuk", "Penyesuaian opname",
                                  catatan=f"Selisih opname {oid}", user=user, ref=oid,
                                  persist=False, waktu=waktu, silent=True)
        o["status"] = "Diterapkan"
        o["diterapkan"] = now_str()
        self.log_event(user, "Terapkan opname",
                       f"{oid}: {len(masuk_lines)} penambahan, {len(keluar_lines)} pengurangan")
        self.save()
        return len(masuk_lines), len(keluar_lines)

    def delete_opname(self, oid, user):
        o = self.find_opname(oid)
        if o and o["status"] != "Diterapkan":
            self.opnames.remove(o)
            self.log_event(user, "Hapus opname", oid)
            self.save()
            return True
        return False

    # ---------- pesanan produksi / pembelian ----------
    def add_order(self, data, user):
        o = {"id": self.next_id("PO", data["tanggal"], 3), "waktu": now_str(), "user": user,
             "status": "Draft", "tgl_diterima": ""}
        o.update(data)
        self.orders.append(o)
        self.log_event(user, "Buat pesanan", f"{o['id']} ({o['jenis']})")
        self.save()
        return o

    def find_order(self, oid):
        for o in self.orders:
            if o["id"] == oid:
                return o
        return None

    def update_order(self, oid, data, user):
        o = self.find_order(oid)
        if not o or o["status"] in ("Diterima", "Dibatalkan"):
            raise ValueError("Pesanan tidak bisa diubah.")
        o.update(data)
        self.log_event(user, "Ubah pesanan", oid)
        self.save()

    def set_order_status(self, oid, status, user):
        o = self.find_order(oid)
        if not o:
            return
        if o["status"] in ("Diterima", "Dibatalkan"):
            raise ValueError("Pesanan sudah selesai/dibatalkan.")
        o["status"] = status
        self.log_event(user, f"Pesanan {status}", oid)
        self.save()

    def receive_order(self, oid, tanggal, qtys, user):
        """qtys: {kode: jumlah diterima}. Membuat transaksi Masuk untuk tiap barang."""
        o = self.find_order(oid)
        if not o or o["status"] in ("Diterima", "Dibatalkan"):
            raise ValueError("Pesanan tidak bisa diterima.")
        lines = []
        for it in o["items"]:
            q = int(qtys.get(it["kode"], it["qty"]))
            it["diterima"] = q
            if q > 0:
                lines.append({"kode": it["kode"], "jumlah": q})
        if not lines:
            raise ValueError("Tidak ada jumlah diterima.")
        alasan = "Hasil produksi" if o["jenis"] == "Produksi" else "Pembelian"
        self.add_transactions(lines, tanggal, "Masuk", alasan, catatan=f"Penerimaan {oid}",
                              supplier=o.get("supplier", ""), user=user, ref=oid,
                              persist=False, silent=True)
        o["status"] = "Diterima"
        o["tgl_diterima"] = tanggal
        self.log_event(user, "Terima pesanan", f"{oid}: {len(lines)} barang")
        self.save()
        return lines

    def delete_order(self, oid, user):
        o = self.find_order(oid)
        if o and o["status"] in ("Draft", "Dibatalkan"):
            self.orders.remove(o)
            self.log_event(user, "Hapus pesanan", oid)
            self.save()
            return True
        return False

    # ---------- data awal & contoh ----------
    def seed_all(self):
        """Isi database dengan data resmi Sakinah Mart (50 barang + 100 transaksi dari Excel)."""
        keep_users = getattr(self, "_legacy_users", None)
        self.settings = copy.deepcopy(DEFAULT_SETTINGS)
        self.settings["tanggal_mulai"] = SAKINAH_START_DATE
        self.settings["dataset_id"] = SAKINAH_DATASET_ID
        self.settings["referensi_rata_rata"] = copy.deepcopy(SAKINAH_RATA_RATA)
        self.users = keep_users or default_users()
        self.products, self.transactions, self.opnames, self.orders = {}, [], [], []
        self.logs, self.counter = [], {}
        self.suppliers = [{"id": sid, "nama": n, "telepon": tel, "alamat": al, "produk": pr,
                           "catatan": "", "aktif": True}
                          for sid, n, tel, al, pr in DEFAULT_SUPPLIERS]
        self.seed_products()
        self.seed_demo()
        self._dirty = True

    def seed_products(self):
        """50 barang dari Excel dengan seluruh atribut asli (HPP/lokasi/pemasok tidak ada di Excel: dikosongkan)."""
        for (nomor, kelompok, kode, nama, sub, sat, awal, mn, harga, konversi, catatan,
             s_akhir) in SAKINAH_PRODUCTS:
            self.products[kode] = normalize_product({
                "kode": kode, "nama": nama, "kategori": kelompok, "subkategori": sub, "satuan": sat,
                "stok_awal": awal, "stok_min": mn, "harga": harga, "hpp": 0, "lokasi": "",
                "supplier": "", "catatan": catatan, "konversi": konversi, "nomor": nomor,
                "kelompok_excel": kelompok, "stok_akhir_excel": s_akhir,
                "sumber_data": "Excel Sakinah Mart"})

    def seed_demo(self, user="migrasi-excel"):
        """Catat 100 transaksi Excel melalui jalur transaksi aplikasi (validasi saldo + FEFO tetap berlaku).
        Aman dipanggil ulang: baris Excel yang sudah tercatat dilewati (tidak ada duplikasi)."""
        done = {t.get("excel_baris") for t in self.transactions if t.get("sumber_data") == "Excel Sakinah Mart"}
        added = 0
        for baris, kode, tanggal, jenis, jumlah, ket in SAKINAH_TRANSACTIONS:
            if baris in done or kode not in self.products:
                continue
            alasan = "Penjualan" if (jenis == "Keluar" and ket.lower().startswith("penjualan")) else "Lainnya"
            created = self.add_transactions(
                [{"kode": kode, "jumlah": jumlah}], tanggal, jenis, alasan, catatan=ket, supplier="",
                user=user, ref="EXCEL-R%d" % baris, demo=False, persist=False, check=True,
                waktu="%s %s" % (tanggal, "08:00:00" if jenis == "Masuk" else "17:00:00"), silent=True)
            for t in created:
                t["excel_baris"], t["keterangan_asli"], t["sumber_data"] = baris, ket, "Excel Sakinah Mart"
            added += 1
        self.log_event("sistem", "Data Sakinah Mart",
                       "%d barang dan %d transaksi Excel dimasukkan" % (len(self.products), added))
        self._dirty = True
        return added

    def remove_demo(self, user=""):
        before = len(self.transactions)
        self.transactions = [t for t in self.transactions if not t.get("demo")]
        self.orders = [o for o in self.orders if not o.get("demo")]
        self._dirty = True
        removed = before - len(self.transactions)
        self.log_event(user, "Hapus data contoh", f"{removed} transaksi")
        self.save()
        return removed

    def factory_reset(self, mode="demo", user=""):
        """mode: 'demo' (barang + data contoh), 'bersih' (barang contoh tanpa transaksi),
        'kosong' (tanpa barang sama sekali)."""
        keep_users = self.users
        self.seed_all() if mode == "demo" else self._reset_empty(mode)
        self.users = keep_users
        self.log_event(user, "Reset data", f"mode {mode}")
        self.save()

    def _reset_empty(self, mode):
        self.settings = copy.deepcopy(DEFAULT_SETTINGS)
        self.settings["tanggal_mulai"] = dt.date.today().isoformat()
        self.products, self.transactions, self.opnames, self.orders = {}, [], [], []
        self.logs, self.counter = [], {}
        self.suppliers = [{"id": sid, "nama": n, "telepon": tel, "alamat": al, "produk": pr,
                           "catatan": "", "aktif": True}
                          for sid, n, tel, al, pr in DEFAULT_SUPPLIERS[:1]]
        if mode == "bersih":
            self.seed_products()
        self._dirty = True

    # ---------- ekspor & impor ----------
    OBSERVASI_HEADERS = ["Kode Barang", "Nama Barang/Produk", "Kategori", "Satuan", "Stok Awal",
                         "Stok Minimum", "Harga per Unit", "Tanggal Transaksi", "Hari ke-",
                         "Jenis Transaksi", "Jumlah Transaksi", "Keterangan"]

    def export_observasi_rows(self, start=None, end=None):
        """Baris sesuai format formulir observasi (satu baris per transaksi aktif)."""
        rows = []
        trxs = sorted(self.trx_in_range(start, end), key=trx_key)
        seen = set()
        for t in trxs:
            p = self.products.get(t["kode"])
            if not p:
                continue
            seen.add(t["kode"])
            rows.append([p["kode"], p["nama"], p.get("subkategori") or p["kategori"], p["satuan"], p["stok_awal"],
                         p["stok_min"], p["harga"], t["tanggal"], f"Hari ke-{self.observation_day(t['tanggal'])}",
                         t["jenis"], t["jumlah"], t.get("keterangan_asli") or t["alasan"]])
        for p in self.sorted_products():
            if p["kode"] not in seen:
                rows.append([p["kode"], p["nama"], p.get("subkategori") or p["kategori"], p["satuan"], p["stok_awal"],
                             p["stok_min"], p["harga"], "", "", "", "", ""])
        return rows

    def import_products_csv(self, path, update_existing=False, user=""):
        rows = read_csv_rows(path, PRODUCT_HEADERS)
        ok, fail, msgs = 0, 0, []
        for i, r in enumerate(rows, start=2):
            nama = r.get("nama", "").strip()
            if not nama:
                fail += 1
                msgs.append(f"Baris {i}: nama kosong.")
                continue
            data = {"nama": nama, "kategori": r.get("kategori") or "Food",
                    "subkategori": r.get("subkategori", ""), "konversi": r.get("konversi", ""),
                    "satuan": r.get("satuan") or "pcs",
                    "stok_awal": parse_int(r.get("stok_awal", 0)),
                    "stok_min": parse_int(r.get("stok_min", 0)),
                    "harga": parse_int(r.get("harga", 0)), "hpp": parse_int(r.get("hpp", 0)),
                    "lokasi": r.get("lokasi", ""), "catatan": r.get("catatan", "")}
            kode = (r.get("kode") or "").strip().upper()
            try:
                if kode and kode in self.products:
                    if update_existing:
                        self.update_product(kode, data, user)
                        ok += 1
                    else:
                        fail += 1
                        msgs.append(f"Baris {i}: kode {kode} sudah ada (dilewati).")
                else:
                    data["kode"] = kode
                    self.add_product(data, user)
                    ok += 1
            except ValueError as exc:
                fail += 1
                msgs.append(f"Baris {i}: {exc}")
        return ok, fail, msgs

    def import_transactions_csv(self, path, user=""):
        rows = read_csv_rows(path, TRX_HEADERS)
        parsed, fail, msgs = [], 0, []
        for i, r in enumerate(rows, start=2):
            d = self.date_from_any(r.get("tanggal", ""))
            kode = (r.get("kode") or "").strip().upper()
            jenis = (r.get("jenis") or "").strip().capitalize()
            qty = parse_int(r.get("jumlah", 0))
            if not d or kode not in self.products or jenis not in JENIS_TRX or qty <= 0:
                fail += 1
                msgs.append(f"Baris {i}: data tidak valid (tanggal/kode/jenis/jumlah).")
                continue
            alasan = r.get("alasan") or ("Penjualan" if jenis == "Keluar" else "Hasil produksi")
            parsed.append((d, i, kode, jenis, qty, alasan, r.get("catatan", "")))
        parsed.sort(key=lambda x: (x[0], 0 if x[3] == "Masuk" else 1, x[1]))
        ok = 0
        for d, i, kode, jenis, qty, alasan, catatan in parsed:
            try:
                self.add_transactions([{"kode": kode, "jumlah": qty}], d.isoformat(), jenis, alasan,
                                      catatan=catatan or "Impor CSV", user=user, persist=False,
                                      silent=True)
                ok += 1
            except ValueError as exc:
                fail += 1
                msgs.append(f"Baris {i}: {exc}")
        if ok:
            self.log_event(user, "Impor transaksi", f"{ok} baris dari CSV")
            self.save()
        return ok, fail, msgs


# ==============================================================================
#  KOMPONEN UI KUSTOM
# ==============================================================================
def round_rect(canvas, x1, y1, x2, y2, r, **kw):
    r = max(0, min(r, (x2 - x1) / 2, (y2 - y1) / 2))
    pts = [x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y2 - r, x2, y2,
           x2 - r, y2, x1 + r, y2, x1, y2, x1, y2 - r, x1, y1 + r, x1, y1]
    return canvas.create_polygon(pts, smooth=True, **kw)


def card_frame(parent, **kw):
    """Kartu putih dengan garis tepi tipis."""
    return tk.Frame(parent, bg=T.CARD, highlightthickness=1,
                    highlightbackground=T.BORDER, highlightcolor=T.BORDER, **kw)


def styled_entry(parent, var=None, width=24, font=None, justify="left", show="", state="normal"):
    return tk.Entry(parent, textvariable=var, width=width, font=font or F(10), bd=0,
                    relief="flat", bg=T.INPUT, fg=T.TEXT, insertbackground=T.TEXT,
                    highlightthickness=1, highlightbackground=T.BORDER,
                    highlightcolor=T.PRIMARY, justify=justify, show=show, state=state,
                    disabledbackground=T.CHIP, disabledforeground=T.MUTED)


def styled_combo(parent, values, var=None, width=18, state="readonly"):
    return ttk.Combobox(parent, values=values, textvariable=var, width=width,
                        state=state, font=F(10))


def section_title(parent, text, bg=None, size=12):
    return tk.Label(parent, text=text, font=F(size, "bold"), fg=T.TEXT,
                    bg=bg or parent.cget("bg"), anchor="w")


def muted_label(parent, text, bg=None, size=9, **kw):
    return tk.Label(parent, text=text, font=F(size), fg=T.MUTED,
                    bg=bg or parent.cget("bg"), anchor="w", **kw)


def badge(parent, text, fg, bg, size=8, padx=7, pady=1):
    return tk.Label(parent, text=text, font=F(size, "bold"), fg=fg, bg=bg,
                    padx=px(padx), pady=px(pady))


def status_badge(parent, status, size=8):
    fg, bg = STATUS_STYLE.get(status, (T.MUTED, "#E9F2EB"))
    return badge(parent, status, fg, bg, size)


def form_label(parent, text, bg=None):
    return tk.Label(parent, text=text, font=F(10, "bold"), fg=T.TEXT,
                    bg=bg or parent.cget("bg"), anchor="w")


class RoundButton(tk.Canvas):
    """Tombol dengan sudut membulat, efek hover & tekan."""

    def __init__(self, master, text="", command=None, bg=None, fg="white", hover=None,
                 radius=10, font=None, padx=18, pady=9, width=None, height=None,
                 parent_bg=None, outline=None, disabled_bg="#CFE0D3"):
        try:
            pbg = parent_bg or master.cget("bg")
        except tk.TclError:
            pbg = T.CARD
        super().__init__(master, bg=pbg, highlightthickness=0, bd=0, cursor="hand2")
        self.text = text
        self.command = command
        self.fg = fg
        self.base = bg or T.PRIMARY
        self.hover_color = hover or shade(self.base, -8)
        self.press_color = shade(self.base, -16)
        self.radius = radius
        self.font = font or F(10, "bold")
        self.outline = outline
        self.disabled_bg = disabled_bg
        self.enabled = True
        meas = tkfont.Font(font=self.font)
        w = width or meas.measure(text) + px(padx) * 2
        h = height or meas.metrics("linespace") + px(pady) * 2
        self.configure(width=w, height=h)
        self.bind("<Configure>", lambda e: self._draw())
        self.bind("<Enter>", self._enter)
        self.bind("<Leave>", lambda e: self._draw())
        self.bind("<ButtonPress-1>", self._press)
        self.bind("<ButtonRelease-1>", self._release)
        self._draw()

    def _draw(self, color=None):
        self.delete("all")
        w, h = self.winfo_width(), self.winfo_height()
        if w < 4:
            w, h = int(float(self["width"])), int(float(self["height"]))
        col = color or (self.base if self.enabled else self.disabled_bg)
        round_rect(self, 1, 1, w - 1, h - 1, px(self.radius), fill=col,
                   outline=self.outline or col)
        self.create_text(w / 2, h / 2, text=self.text, font=self.font,
                         fill=self.fg if (self.enabled or self.outline is None) else "#FFFFFF")

    def _enter(self, _):
        if self.enabled:
            self._draw(self.hover_color)

    def _press(self, _):
        if self.enabled:
            self._draw(self.press_color)

    def _release(self, e):
        if not self.enabled:
            return
        inside = 0 <= e.x <= self.winfo_width() and 0 <= e.y <= self.winfo_height()
        self._draw(self.hover_color if inside else None)
        if inside and self.command:
            self.command()

    def set_text(self, text):
        self.text = text
        self._draw()

    def set_enabled(self, flag):
        self.enabled = flag
        self.configure(cursor="hand2" if flag else "arrow")
        self._draw()


def flat_button(parent, text, command, bg=None, fg=None, hover=None, font=None,
                padx=8, pady=2):
    """Tombol teks datar (Label) yang ringan untuk baris-baris daftar."""
    bg = bg or parent.cget("bg")
    hv = hover or shade(bg, -6)
    lbl = tk.Label(parent, text=text, bg=bg, fg=fg or T.TEXT, font=font or F(10, "bold"),
                   padx=padx, pady=pady, cursor="hand2")
    lbl.bind("<Enter>", lambda e: lbl.configure(bg=hv))
    lbl.bind("<Leave>", lambda e: lbl.configure(bg=bg))
    lbl.bind("<Button-1>", lambda e: command())
    return lbl


class Tooltip:
    """Petunjuk kecil saat kursor berada di atas widget."""

    def __init__(self, widget, text):
        self.widget, self.text, self.tip = widget, text, None
        widget.bind("<Enter>", self.show, add="+")
        widget.bind("<Leave>", self.hide, add="+")

    def show(self, _=None):
        if self.tip or not self.text:
            return
        x = self.widget.winfo_rootx() + 12
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 6
        self.tip = tk.Toplevel(self.widget)
        self.tip.wm_overrideredirect(True)
        self.tip.wm_geometry(f"+{x}+{y}")
        tk.Label(self.tip, text=self.text, bg="#12301D", fg="white", font=F(9), padx=px(8),
                 pady=px(4)).pack()

    def hide(self, _=None):
        if self.tip is not None:
            self.tip.destroy()
            self.tip = None


class ScrollFrame(tk.Frame):
    """Area yang bisa di-scroll; roda mouse hanya aktif saat kursor di atasnya."""

    _registry = []
    _installed = False

    def __init__(self, master, bg=None, **kw):
        bg = bg or T.BG
        super().__init__(master, bg=bg, **kw)
        self.canvas = tk.Canvas(self, bg=bg, highlightthickness=0, bd=0)
        self.vsb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.inner = tk.Frame(self.canvas, bg=bg)
        self.window = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.canvas.configure(yscrollcommand=self.vsb.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        # Scrollbar tidak ditampilkan; scroll via roda mouse/touchpad.
        # self.vsb.pack(side="right", fill="y")
        self.inner.bind("<Configure>", self._on_inner)
        self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfigure(self.window, width=e.width))
        ScrollFrame._registry.append(self)
        self.bind("<Destroy>", lambda e: self._unregister(e))
        if not ScrollFrame._installed:
            top = self.winfo_toplevel()
            for seq in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
                top.bind_all(seq, ScrollFrame._dispatch, add="+")
            ScrollFrame._installed = True

    def _unregister(self, event):
        if event.widget is self and self in ScrollFrame._registry:
            ScrollFrame._registry.remove(self)

    def _on_inner(self, _):
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def _inside(self, e):
        try:
            x, y = self.winfo_rootx(), self.winfo_rooty()
            return (self.winfo_viewable() and x <= e.x_root <= x + self.winfo_width()
                    and y <= e.y_root <= y + self.winfo_height())
        except tk.TclError:
            return False

    @staticmethod
    def _dispatch(e):
        if e.num == 4:
            step = -1
        elif e.num == 5:
            step = 1
        else:
            step = -1 if e.delta > 0 else 1
        for sf in reversed(ScrollFrame._registry):
            if sf._inside(e):
                if sf.inner.winfo_reqheight() > sf.canvas.winfo_height():
                    sf.canvas.yview_scroll(step * 2, "units")
                break

    def scroll_top(self):
        self.canvas.yview_moveto(0)


class Segmented(tk.Frame):
    """Pilihan bergaya chip. Terhubung ke tk.StringVar."""

    def __init__(self, master, options, variable, command=None, bg=None, font=None,
                 padx=12, pady=5, gap=6, fill=False, normal_bg=None):
        bg = bg or master.cget("bg")
        super().__init__(master, bg=bg)
        self.var = variable
        self.command = command
        self.normal_bg = normal_bg or T.PRIMARY_SOFT
        self.labels = {}
        for i, opt in enumerate(options):
            lbl = tk.Label(self, text=opt, font=font or F(9, "bold"), padx=px(padx),
                           pady=px(pady), cursor="hand2", bg=self.normal_bg, fg=T.TEXT)
            lbl.grid(row=0, column=i, sticky="ew", padx=(0, px(gap)) if i < len(options) - 1 else 0)
            if fill:
                self.grid_columnconfigure(i, weight=1, uniform="seg")
            lbl.bind("<Button-1>", lambda e, o=opt: self.select(o))
            lbl.bind("<Enter>", lambda e, o=opt: self._hover(o, True))
            lbl.bind("<Leave>", lambda e, o=opt: self._hover(o, False))
            self.labels[opt] = lbl
        self._trace = self.var.trace_add("write", lambda *a: self._paint())
        self.bind("<Destroy>", self._on_destroy)
        self._paint()

    def _on_destroy(self, event):
        if event.widget is self:
            try:
                self.var.trace_remove("write", self._trace)
            except (tk.TclError, ValueError):
                pass

    def select(self, opt):
        self.var.set(opt)
        if self.command:
            self.command()

    def _hover(self, opt, on):
        if self.var.get() != opt:
            self.labels[opt].configure(bg=shade(self.normal_bg, -5) if on else self.normal_bg)

    def _paint(self):
        if not self.winfo_exists():
            return
        for opt, lbl in self.labels.items():
            if opt == self.var.get():
                lbl.configure(bg=T.PRIMARY, fg="white")
            else:
                lbl.configure(bg=self.normal_bg, fg=T.TEXT)


class Toast:
    """Notifikasi kecil di pojok kanan bawah."""

    _current = None

    @classmethod
    def show(cls, widget, text, kind="info", ms=2800):
        spec = {"info": (T.INFO, "ℹ"), "success": (T.SUCCESS, "✔"),
                "error": (T.DANGER, "✖"), "warn": (T.WARN, "⚠")}
        color, icon = spec.get(kind, spec["info"])
        cls._dismiss()
        top = widget.winfo_toplevel()
        box = tk.Frame(top, bg=color)
        tk.Label(box, text=f"{icon}  {text}", bg=color, fg="white", font=F(11, "bold"),
                 padx=px(18), pady=px(12), justify="left", wraplength=px(480)).pack()
        box.place(relx=1.0, rely=1.0, x=-px(24), y=-px(24), anchor="se")
        box.lift()
        cls._current = box
        box.after(ms, lambda b=box: cls._dismiss(b))

    @classmethod
    def _dismiss(cls, box=None):
        if cls._current is not None and (box is None or box is cls._current):
            try:
                cls._current.destroy()
            except tk.TclError:
                pass
            cls._current = None


class Modal(tk.Toplevel):
    """Dasar semua dialog: header berwarna, terpusat, fokus terkunci."""

    def __init__(self, master, title, width, height, subtitle=""):
        super().__init__(master)
        self.withdraw()
        self.title(title)
        self.configure(bg=T.CARD)
        root = master.winfo_toplevel()
        self.transient(root)
        self.resizable(False, False)
        w, h = px(width), px(height)
        root.update_idletasks()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        x = root.winfo_rootx() + max(0, (root.winfo_width() - w) // 2)
        y = root.winfo_rooty() + max(0, (root.winfo_height() - h) // 2)
        x, y = min(x, sw - w - 10), min(y, sh - h - 60)
        self.geometry(f"{w}x{h}+{max(x, 0)}+{max(y, 0)}")
        head = tk.Frame(self, bg=T.PRIMARY)
        head.pack(fill="x")
        tk.Label(head, text=title, bg=T.PRIMARY, fg="white", font=F(13, "bold"),
                 anchor="w").pack(anchor="w", padx=px(22), pady=(px(14), 0 if subtitle else px(14)))
        if subtitle:
            tk.Label(head, text=subtitle, bg=T.PRIMARY, fg="#E2F5E6", font=F(9),
                     anchor="w").pack(anchor="w", padx=px(22), pady=(px(2), px(14)))
        self.body = tk.Frame(self, bg=T.CARD)
        self.body.pack(fill="both", expand=True, padx=px(22), pady=px(16))
        self.bind("<Escape>", lambda e: self.destroy())

    def present(self):
        self.deiconify()
        self.lift()
        self.update_idletasks()
        try:
            self.wait_visibility()
            self.grab_set()
        except tk.TclError:
            pass
        self.focus_force()

    def actions_bar(self):
        bar = tk.Frame(self.body, bg=T.CARD)
        bar.pack(fill="x", side="bottom", pady=(px(10), 0))
        return bar


class KpiCard(tk.Frame):
    """Kartu indikator: ikon, judul, nilai besar, keterangan."""

    def __init__(self, master, icon, title, accent=T.PRIMARY, soft=T.PRIMARY_SOFT, command=None):
        super().__init__(master, bg=T.CARD, highlightthickness=1, highlightbackground=T.BORDER)
        GradientCanvas(self, [accent, T.ACCENT], height=px(4)).pack(side="top", fill="x")
        pad = px(16)
        top = tk.Frame(self, bg=T.CARD)
        top.pack(fill="x", padx=pad, pady=(pad, 0))
        badge_lbl = tk.Label(top, text=icon, font=FE(15), bg=soft, width=3, pady=px(3))
        badge_lbl.pack(side="left")
        tk.Label(top, text=title, font=F(10, "bold"), fg=T.MUTED, bg=T.CARD).pack(
            side="left", padx=(px(10), 0))
        self.value = tk.Label(self, text="-", font=F(20, "bold"), fg=T.TEXT, bg=T.CARD, anchor="w")
        self.value.pack(fill="x", padx=pad, pady=(px(8), 0))
        self.sub = tk.Label(self, text="", font=F(9), fg=T.MUTED, bg=T.CARD, anchor="w")
        self.sub.pack(fill="x", padx=pad, pady=(0, pad))
        self.accent = accent
        if command:
            self.configure(cursor="hand2")
            for w in (self, top, badge_lbl, self.value, self.sub):
                w.bind("<Button-1>", lambda e: command(), add="+")

    def set(self, value, sub="", sub_color=None):
        self.value.configure(text=value)
        self.sub.configure(text=sub, fg=sub_color or T.MUTED)


class NavItem(tk.Frame):
    """Menu navigasi di sidebar."""

    def __init__(self, master, icon, text, hint, command):
        super().__init__(master, bg=T.SIDEBAR, cursor="hand2")
        self.command = command
        self.active = False
        self.bar = tk.Frame(self, width=px(4), bg=T.SIDEBAR)
        self.bar.pack(side="left", fill="y")
        self.icon = tk.Label(self, text=icon, font=FE(12), bg=T.SIDEBAR, fg=T.SIDEBAR_TEXT, width=3)
        self.icon.pack(side="left", pady=px(6))
        self.text = tk.Label(self, text=text, font=F(10, "bold"), bg=T.SIDEBAR,
                             fg=T.SIDEBAR_TEXT, anchor="w")
        self.text.pack(side="left", fill="x", expand=True)
        self.count = tk.Label(self, text="", font=F(8, "bold"), bg=T.SIDEBAR, fg="white")
        self.count.pack(side="right", padx=(0, px(6)))
        self.hint = tk.Label(self, text=hint, font=F(8), bg=T.SIDEBAR, fg=T.SIDEBAR_MUTED)
        self.hint.pack(side="right", padx=px(8))
        self.parts = (self, self.icon, self.text, self.hint)
        for w in self.parts + (self.count,):
            w.bind("<Button-1>", lambda e=None: self.command())
            w.bind("<Enter>", lambda e=None: self._paint(True))
            w.bind("<Leave>", lambda e=None: self._paint(False))

    def _paint(self, hover):
        bg = T.SIDEBAR_HOVER if (self.active or hover) else T.SIDEBAR
        for w in self.parts + (self.count,):
            w.configure(bg=bg)
        self.bar.configure(bg=T.ACCENT if self.active else bg)
        self.text.configure(fg="white" if self.active else T.SIDEBAR_TEXT)

    def set_active(self, flag):
        self.active = flag
        self._paint(False)

    def set_count(self, n):
        if n:
            self.count.configure(text=f" {n} ", bg=T.DANGER)
        else:
            self.count.configure(text="", bg=T.SIDEBAR_HOVER if self.active else T.SIDEBAR)


# ==============================================================================
#  KALENDER & ISIAN TANGGAL
# ==============================================================================
class CalendarPopup(tk.Toplevel):
    """Kalender kecil untuk memilih tanggal."""

    def __init__(self, anchor, current, on_pick, min_date=None, max_date=None):
        super().__init__(anchor)
        self.withdraw()
        self.overrideredirect(True)
        self.configure(bg=T.BORDER)
        self.on_pick, self.min_date, self.max_date = on_pick, min_date, max_date
        self.sel = current or dt.date.today()
        self.view = self.sel.replace(day=1)
        self.box = tk.Frame(self, bg=T.CARD)
        self.box.pack(padx=1, pady=1)
        self.render()
        x = anchor.winfo_rootx()
        y = anchor.winfo_rooty() + anchor.winfo_height() + 4
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        self.update_idletasks()
        w, h = self.winfo_reqwidth(), self.winfo_reqheight()
        self.geometry(f"+{max(0, min(x, sw - w - 10))}+{max(0, min(y, sh - h - 50))}")
        self.deiconify()
        self.lift()
        self.bind("<Escape>", lambda e: self.destroy())
        self.bind("<FocusOut>", self._focus_out)
        self.focus_force()

    def _focus_out(self, _):
        self.after(150, self._check_focus)

    def _check_focus(self):
        try:
            if self.focus_displayof() is None:
                self.destroy()
        except tk.TclError:
            pass

    def shift(self, months):
        m = self.view.month - 1 + months
        self.view = dt.date(self.view.year + m // 12, m % 12 + 1, 1)
        self.render()

    def ok_date(self, d):
        if self.min_date and d < self.min_date:
            return False
        return not (self.max_date and d > self.max_date)

    def render(self):
        for w in self.box.winfo_children():
            w.destroy()
        head = tk.Frame(self.box, bg=T.PRIMARY)
        head.pack(fill="x")
        flat_button(head, "◀", lambda: self.shift(-1), bg=T.PRIMARY, fg="white", padx=px(10)).pack(side="left")
        flat_button(head, "▶", lambda: self.shift(1), bg=T.PRIMARY, fg="white", padx=px(10)).pack(side="right")
        tk.Label(head, text=f"{BULAN[self.view.month - 1]} {self.view.year}", bg=T.PRIMARY, fg="white",
                 font=F(10, "bold")).pack(pady=px(6))
        grid = tk.Frame(self.box, bg=T.CARD)
        grid.pack(padx=px(8), pady=px(6))
        for i, name in enumerate(("Sen", "Sel", "Rab", "Kam", "Jum", "Sab", "Min")):
            tk.Label(grid, text=name, font=F(8, "bold"), fg=T.MUTED, bg=T.CARD, width=4).grid(row=0, column=i)
        first_wd = self.view.weekday()
        d = self.view - dt.timedelta(days=first_wd)
        today = dt.date.today()
        for r in range(6):
            for c in range(7):
                inmonth = d.month == self.view.month
                allowed = self.ok_date(d)
                if d == self.sel:
                    bg, fg = T.PRIMARY, "white"
                elif d == today:
                    bg, fg = T.ACCENT_SOFT, T.PRIMARY
                else:
                    bg, fg = T.CARD, (T.TEXT if inmonth else T.SUBTLE)
                if not allowed:
                    fg = "#C9DACD"
                lbl = tk.Label(grid, text=str(d.day), font=F(9), bg=bg, fg=fg, width=4, pady=px(3),
                               cursor="hand2" if allowed else "arrow")
                lbl.grid(row=r + 1, column=c, padx=1, pady=1)
                if allowed:
                    lbl.bind("<Button-1>", lambda e, x=d: self.pick(x))
                d += dt.timedelta(days=1)
        foot = tk.Frame(self.box, bg=T.CARD)
        foot.pack(fill="x", pady=(0, px(6)))
        flat_button(foot, "Hari ini", lambda: self.pick(today) if self.ok_date(today) else None,
                    bg=T.PRIMARY_SOFT, fg=T.PRIMARY, font=F(9, "bold"), padx=px(14)).pack()

    def pick(self, d):
        self.on_pick(d)
        self.destroy()


class DateField(tk.Frame):
    """Isian tanggal (TTTT-BB-HH atau 'Hari ke-N') + tombol kalender + keterangan hari."""

    def __init__(self, master, store=None, value=None, width=12, on_change=None, bg=None,
                 allow_future=False, show_hint=True):
        bg = bg or master.cget("bg")
        super().__init__(master, bg=bg)
        self.store, self.on_change, self.allow_future = store, on_change, allow_future
        self.var = tk.StringVar(value=(value or dt.date.today()).isoformat())
        self.entry = styled_entry(self, self.var, width=width, justify="center")
        self.entry.pack(side="left", ipady=px(5))
        self.btn = flat_button(self, "📅", self.open_calendar, bg=T.PRIMARY_SOFT, font=FE(11),
                               padx=px(8), pady=px(3))
        self.btn.pack(side="left", padx=(px(4), 0))
        self.hint = tk.Label(self, text="", font=F(8), fg=T.MUTED, bg=bg)
        if show_hint:
            self.hint.pack(side="left", padx=(px(8), 0))
        self.var.trace_add("write", lambda *a: self._changed())
        self._changed()

    def get_date(self):
        text = self.var.get()
        if self.store:
            return self.store.date_from_any(text)
        return parse_date(text)

    def set_date(self, d):
        self.var.set(d.isoformat() if d else "")

    def iso(self):
        d = self.get_date()
        return d.isoformat() if d else ""

    def valid(self):
        d = self.get_date()
        if not d:
            return False
        return self.allow_future or d <= ref_today()

    def _changed(self):
        d = self.get_date()
        if d is None:
            text, color = "format tidak valid", T.DANGER
        else:
            day = f"{HARI[d.weekday()]}"
            if self.store:
                n = self.store.observation_day(d)
                day += f"  •  Hari ke-{n}" if n >= 1 else "  •  sebelum observasi"
            if not self.allow_future and d > ref_today():
                text, color = day + "  •  tanggal di masa depan", T.DANGER
            else:
                text, color = day, T.MUTED
        self.hint.configure(text=text, fg=color)
        if self.on_change:
            self.on_change()

    def open_calendar(self):
        maxd = None if self.allow_future else ref_today()
        CalendarPopup(self.entry, self.get_date(), self.set_date, max_date=maxd)

    def focus_entry(self):
        self.entry.focus_set()


class SearchCombo(ttk.Combobox):
    """Combobox yang menyaring daftar saat mengetik."""

    def __init__(self, master, values, textvariable=None, width=30, **kw):
        super().__init__(master, values=values, textvariable=textvariable, width=width,
                         font=F(10), **kw)
        self.all_values = list(values)
        self.bind("<KeyRelease>", self._filter)

    def set_values(self, values):
        self.all_values = list(values)
        self.configure(values=self.all_values)

    def _filter(self, event):
        if event.keysym in ("Up", "Down", "Return", "Escape", "Tab"):
            return
        typed = self.get().lower()
        if not typed:
            self.configure(values=self.all_values)
            return
        self.configure(values=[v for v in self.all_values if typed in v.lower()])


# ==============================================================================
#  TABEL (TREEVIEW) HELPER
# ==============================================================================
_NUM_ID = re.compile(r"^-?\d{1,3}(\.\d{3})+$")


def _sort_key(value):
    text = str(value).strip()
    if text.startswith("Rp") or text.startswith("-Rp"):
        text = text.replace("Rp", "").replace(".", "").replace(" ", "")
    elif _NUM_ID.match(text):
        text = text.replace(".", "")
    elif re.match(r"^-?\d+,\d+$", text.replace("%", "").replace(" hari", "")):
        text = text.replace(",", ".")
    text = text.replace("%", "").replace(" porsi", "").replace(" hari", "").replace("Hari ke-", "")
    try:
        return (0, float(text))
    except ValueError:
        return (1, text.lower())


def _tags_of(tree, iid):
    tags = tree.item(iid)["tags"]
    if isinstance(tags, str):
        tags = tags.split()
    return [t for t in tags if t not in ("odd", "even")]


def zebra(tree):
    for idx, iid in enumerate(tree.get_children("")):
        tree.item(iid, tags=_tags_of(tree, iid) + ["odd" if idx % 2 else "even"])


def sort_tree(tree, col, reverse):
    rows = [(tree.set(i, col), i) for i in tree.get_children("")]
    rows.sort(key=lambda r: _sort_key(r[0]), reverse=reverse)
    for idx, (_, iid) in enumerate(rows):
        tree.move(iid, "", idx)
    tree.heading(col, command=lambda: sort_tree(tree, col, not reverse))
    zebra(tree)


def make_tree(parent, columns, height=10, select="browse"):
    """columns: daftar (kunci, judul, lebar, anchor). Mengembalikan (frame, tree)."""
    wrap = tk.Frame(parent, bg=T.CARD)
    tree = ttk.Treeview(wrap, columns=[c[0] for c in columns], show="headings",
                        height=height, style="Pat.Treeview", selectmode=select)
    vsb = ttk.Scrollbar(wrap, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=vsb.set)
    for key, head, width, anchor in columns:
        tree.heading(key, text=head, command=lambda k=key: sort_tree(tree, k, False))
        tree.column(key, width=px(width), minwidth=px(50), anchor=anchor, stretch=True)
    tree.pack(side="left", fill="both", expand=True)
    # Scrollbar tabel disembunyikan tanpa menonaktifkan scrolling.
    # vsb.pack(side="right", fill="y")
    tree.tag_configure("odd", background="#F7FBF8")
    tree.tag_configure("even", background="#FFFFFF")
    tree.tag_configure("habis", foreground=T.DANGER)
    tree.tag_configure("tipis", foreground=T.WARN)
    tree.tag_configure("waspada", foreground="#A16207")
    tree.tag_configure("batal", foreground=T.DANGER)
    tree.tag_configure("nonaktif", foreground=T.SUBTLE)
    tree.tag_configure("masuk", foreground=T.SUCCESS)
    tree.tag_configure("keluar", foreground=T.PRIMARY)
    tree.tag_configure("total", background=T.PRIMARY_SOFT, foreground=T.TEXT)
    return wrap, tree


def tree_selected_ids(tree):
    return list(tree.selection())


def export_csv(parent, default_name, headers, rows):
    path = filedialog.asksaveasfilename(
        parent=parent, defaultextension=".csv", initialfile=default_name,
        filetypes=[("File CSV", "*.csv"), ("Semua file", "*.*")])
    if not path:
        return None
    try:
        with open(path, "w", newline="", encoding="utf-8-sig") as fh:
            writer = csv.writer(fh)
            writer.writerow(headers)
            writer.writerows(rows)
    except OSError as exc:
        messagebox.showerror("Gagal menyimpan", f"File tidak bisa ditulis:\n{exc}", parent=parent)
        return None
    return path


def save_text(parent, default_name, text):
    path = filedialog.asksaveasfilename(parent=parent, defaultextension=".txt", initialfile=default_name,
                                        filetypes=[("Teks", "*.txt"), ("Semua file", "*.*")])
    if not path:
        return None
    try:
        with open(path, "w", encoding="utf-8") as fh:
            fh.write(text)
    except OSError as exc:
        messagebox.showerror("Gagal menyimpan", str(exc), parent=parent)
        return None
    return path


def empty_state(parent, icon, title, hint, bg=None):
    bg = bg or parent.cget("bg")
    box = tk.Frame(parent, bg=bg)
    tk.Label(box, text=icon, font=FE(30), bg=bg).pack()
    tk.Label(box, text=title, font=F(11, "bold"), fg=T.TEXT, bg=bg).pack(pady=(px(6), 0))
    tk.Label(box, text=hint, font=F(9), fg=T.MUTED, bg=bg, justify="center").pack(pady=(px(2), 0))
    return box


def toolbar(parent):
    """Kartu bilah alat. Mengembalikan (kartu, baris)."""
    bar = card_frame(parent)
    row = tk.Frame(bar, bg=T.CARD)
    row.pack(fill="x", padx=px(16), pady=px(12))
    return bar, row


def kpi_grid(parent, specs, columns=4, pad_x=0):
    """Buat grid KpiCard. specs: (ikon, judul, warna, warna lembut[, command])."""
    frame = tk.Frame(parent, bg=parent.cget("bg"))
    for c in range(columns):
        frame.columnconfigure(c, weight=1, uniform="kpi")
    cards = []
    for i, spec in enumerate(specs):
        icon, title, accent, soft = spec[:4]
        cmd = spec[4] if len(spec) > 4 else None
        card = KpiCard(frame, icon, title, accent, soft, command=cmd)
        col = i % columns
        card.grid(row=i // columns, column=col, sticky="nsew",
                  padx=(0 if col == 0 else px(6), 0 if col == columns - 1 else px(6)), pady=px(6))
        cards.append(card)
    return frame, cards


def progress_bar(parent, ratio, color, height=10, bg=None):
    """Batang kemajuan membulat berbasis Canvas."""
    bg = bg or parent.cget("bg")
    canvas = tk.Canvas(parent, height=px(height), bg=bg, highlightthickness=0)

    def draw(_=None):
        canvas.delete("all")
        w, h = canvas.winfo_width(), canvas.winfo_height()
        if w < 4:
            return
        round_rect(canvas, 0, 0, w, h, h / 2, fill="#E4F0E7", outline="")
        if ratio > 0:
            round_rect(canvas, 0, 0, max(h, w * min(1.0, ratio)), h, h / 2, fill=color, outline="")

    canvas.bind("<Configure>", draw)
    return canvas


# ==============================================================================
#  GRAFIK (MATPLOTLIB)
# ==============================================================================
def make_figure():
    fig = Figure(figsize=(6, 3), dpi=100, facecolor="white")
    try:
        fig.set_layout_engine("tight")
    except Exception:
        pass
    return fig


def style_axes(ax):
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    for side in ("left", "bottom"):
        ax.spines[side].set_color(T.BORDER)
    ax.tick_params(colors=T.MUTED, labelsize=8)
    ax.set_facecolor("white")


def note_axes(ax, text):
    ax.axis("off")
    ax.text(0.5, 0.5, text, ha="center", va="center", color=T.MUTED, fontsize=10)


class ChartCard(tk.Frame):
    """Kartu berisi satu grafik Matplotlib. Bila Matplotlib tidak ada, tampil keterangan."""

    def __init__(self, master, title, subtitle="", height=270):
        super().__init__(master, bg=T.CARD, highlightthickness=1, highlightbackground=T.BORDER)
        section_title(self, title, size=11).pack(anchor="w", padx=px(16), pady=(px(14), 0))
        if subtitle:
            muted_label(self, subtitle).pack(anchor="w", padx=px(16))
        self.fig = self.canvas = None
        if MPL_OK:
            self.fig = make_figure()
            self.canvas = FigureCanvasTkAgg(self.fig, master=self)
            widget = self.canvas.get_tk_widget()
            widget.configure(height=px(height), bg="white", highlightthickness=0)
            widget.pack(fill="both", expand=True, padx=px(10), pady=(px(4), px(10)))
        else:
            tk.Label(self, text="Grafik membutuhkan Matplotlib.\nInstal: pip install matplotlib",
                     font=F(10), fg=T.MUTED, bg=T.CARD, height=8).pack(fill="both", expand=True)

    def render(self, draw_fn):
        if not MPL_OK or self.fig is None:
            return
        self.fig.clear()
        try:
            draw_fn(self.fig)
        except Exception as exc:  # grafik tidak boleh merusak halaman
            ax = self.fig.add_subplot(111)
            note_axes(ax, f"Grafik gagal dibuat\n{exc}")
        self.canvas.draw_idle()


# ==============================================================================
#  DIALOG
# ==============================================================================
def grid_field(form, row, label, widget, ipady=6, sticky="ew", colspan=1):
    """Tempatkan satu baris formulir: label di kiri, widget di kanan."""
    tk.Label(form, text=label, font=F(10, "bold"), bg=form.cget("bg"), fg=T.TEXT, anchor="w").grid(
        row=row, column=0, sticky="w", pady=px(6), padx=(0, px(14)))
    widget.grid(row=row, column=1, columnspan=colspan, sticky=sticky, ipady=px(ipady) if ipady else 0)
    return widget


def print_text(text, parent):
    """Kirim teks ke printer bila memungkinkan; selain itu simpan ke file sementara."""
    path = os.path.join(tempfile.gettempdir(), "cetak_sakinah_mart.txt")
    try:
        with open(path, "w", encoding="utf-8") as fh:
            fh.write(text)
        if sys.platform.startswith("win"):
            os.startfile(path, "print")  # type: ignore[attr-defined]
        else:
            subprocess.Popen(["lp", path], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        return True
    except Exception:
        messagebox.showinfo("Cetak", f"Printer tidak terdeteksi.\nBerkas disimpan di:\n{path}", parent=parent)
        return False


class TextViewer(Modal):
    """Menampilkan teks (bukti transaksi, ringkasan laporan) dengan aksi simpan/salin/cetak."""

    def __init__(self, master, title, text, filename="dokumen.txt", subtitle="", width=600, height=640):
        super().__init__(master, title, width, height, subtitle)
        self.text, self.filename = text, filename
        wrap = tk.Frame(self.body, bg="#FBFFFB", highlightthickness=1, highlightbackground=T.BORDER)
        wrap.pack(fill="both", expand=True)
        box = tk.Text(wrap, font=(T.MONO, 10), bg=T.INPUT, fg=T.TEXT, insertbackground=T.TEXT, bd=0, relief="flat",
                      padx=px(16), pady=px(14), wrap="none", cursor="arrow")
        vsb = ttk.Scrollbar(wrap, orient="vertical", command=box.yview)
        box.configure(yscrollcommand=vsb.set)
        # Scrollbar teks disembunyikan; scroll tetap tersedia.
        # vsb.pack(side="right", fill="y")
        box.pack(fill="both", expand=True)
        box.insert("1.0", text)
        box.configure(state="disabled")
        actions = self.actions_bar()
        RoundButton(actions, "Simpan", self.save, bg=T.PRIMARY_SOFT, fg=T.TEXT).pack(side="left")
        RoundButton(actions, "Salin", self.copy, bg=T.PRIMARY_SOFT, fg=T.TEXT).pack(side="left", padx=px(6))
        RoundButton(actions, "Cetak", lambda: print_text(self.text, self), bg=T.ACCENT).pack(side="left")
        RoundButton(actions, "Tutup", self.destroy).pack(side="right")
        self.present()

    def save(self):
        if save_text(self, self.filename, self.text):
            Toast.show(self, "Berkas disimpan", "success")

    def copy(self):
        self.clipboard_clear()
        self.clipboard_append(self.text)
        Toast.show(self, "Disalin ke clipboard", "success")


class PromptDialog(Modal):
    """Dialog konfirmasi dengan isian opsional atau kata kunci yang harus diketik."""

    def __init__(self, master, title, message, on_ok, ok_text="Lanjutkan", expect=None, show="",
                 danger=False, input_label=None, default="", height=300, allow_empty=True):
        super().__init__(master, title, 470, height)
        self.on_ok, self.expect, self.allow_empty = on_ok, expect, allow_empty
        tk.Label(self.body, text=message, font=F(10), fg=T.TEXT, bg=T.CARD, justify="left",
                 wraplength=px(410), anchor="w").pack(fill="x")
        self.var = tk.StringVar(value=default)
        self.entry = None
        if expect or input_label:
            label = input_label or f"Ketik  {expect}  untuk melanjutkan"
            tk.Label(self.body, text=label, font=F(10, "bold"), fg=T.TEXT, bg=T.CARD,
                     anchor="w").pack(fill="x", pady=(px(14), px(4)))
            self.entry = styled_entry(self.body, self.var, width=34, show=show)
            self.entry.pack(fill="x", ipady=px(7))
            self.entry.bind("<Return>", lambda e: self.confirm())
        self.err = tk.Label(self.body, text="", font=F(9), fg=T.DANGER, bg=T.CARD, anchor="w")
        self.err.pack(fill="x", pady=(px(6), 0))
        actions = self.actions_bar()
        RoundButton(actions, "Batal", self.destroy, bg=T.PRIMARY_SOFT, fg=T.TEXT).pack(side="left")
        RoundButton(actions, ok_text, self.confirm, bg=T.DANGER if danger else T.PRIMARY).pack(side="right")
        self.present()
        if self.entry:
            self.entry.focus_set()

    def confirm(self):
        value = self.var.get().strip()
        if self.expect is not None and value != self.expect:
            self.err.configure(text="Teks yang diketik belum sesuai.")
            return
        if not self.allow_empty and not value:
            self.err.configure(text="Isian tidak boleh kosong.")
            return
        self.destroy()
        self.on_ok(value)


class ProductDialog(Modal):
    """Tambah atau ubah data barang (master data sesuai formulir observasi)."""

    def __init__(self, master, app, product, on_done):
        editing = product is not None
        super().__init__(master, "Ubah data barang" if editing else "Tambah barang baru", 600, 860,
                         "Lengkapi data sesuai formulir observasi inventory")
        self.app, self.store, self.product, self.on_done = app, app.store, product, on_done
        p = product or {}
        st = self.store
        default_cat = p.get("kategori") or (st.categories()[0] if st.categories() else "Food")
        self.kode_touched = editing
        self.v = {
            "kode": tk.StringVar(value=p.get("kode", st.next_code(default_cat))),
            "nama": tk.StringVar(value=p.get("nama", "")),
            "kategori": tk.StringVar(value=default_cat),
            "satuan": tk.StringVar(value=p.get("satuan", (st.units() or ["pcs"])[0])),
            "subkategori": tk.StringVar(value=p.get("subkategori", "")),
            "konversi": tk.StringVar(value=p.get("konversi", "")),
            "stok_awal": tk.StringVar(value=str(p.get("stok_awal", 0))),
            "stok_min": tk.StringVar(value=str(p.get("stok_min", 0))),
            "harga": tk.StringVar(value=str(p.get("harga", ""))),
            "hpp": tk.StringVar(value=str(p.get("hpp", ""))),
            "supplier": tk.StringVar(value=p.get("supplier", "")),
            "lokasi": tk.StringVar(value=p.get("lokasi", "")),
            "catatan": tk.StringVar(value=p.get("catatan", "")),
        }
        self.aktif = tk.BooleanVar(value=p.get("aktif", True))
        form = tk.Frame(self.body, bg=T.CARD)
        form.pack(fill="x")
        form.grid_columnconfigure(1, weight=1)
        self.kode_entry = styled_entry(form, self.v["kode"], width=28,
                                       state="disabled" if editing else "normal")
        grid_field(form, 0, "Kode barang", self.kode_entry)
        self.kode_entry.bind("<KeyRelease>", lambda e: setattr(self, "kode_touched", True))
        grid_field(form, 1, "Nama barang/produk", styled_entry(form, self.v["nama"], width=28))
        cat = ttk.Combobox(form, textvariable=self.v["kategori"], values=st.categories(), font=F(10))
        grid_field(form, 2, "Kategori", cat, ipady=4)
        cat.bind("<<ComboboxSelected>>", lambda e: self.suggest_code())
        cat.bind("<FocusOut>", lambda e: self.suggest_code())
        unit = ttk.Combobox(form, textvariable=self.v["satuan"], values=st.units(), font=F(10))
        grid_field(form, 3, "Satuan", unit, ipady=4)
        grid_field(form, 4, "Stok awal (awal observasi)", styled_entry(form, self.v["stok_awal"], width=28))
        grid_field(form, 5, "Stok minimum", styled_entry(form, self.v["stok_min"], width=28))
        grid_field(form, 6, "Harga per unit (Rp)", styled_entry(form, self.v["harga"], width=28))
        grid_field(form, 7, "Harga pokok / HPP (Rp)", styled_entry(form, self.v["hpp"], width=28))
        sup = ttk.Combobox(form, textvariable=self.v["supplier"], values=[""] + st.supplier_names(),
                           font=F(10))
        grid_field(form, 8, "Pemasok utama", sup, ipady=4)
        grid_field(form, 9, "Lokasi rak", styled_entry(form, self.v["lokasi"], width=28))
        grid_field(form, 10, "Catatan", styled_entry(form, self.v["catatan"], width=28))
        sub = ttk.Combobox(form, textvariable=self.v["subkategori"], values=st.subcategories(), font=F(10))
        grid_field(form, 11, "Sub-kategori (turunan)", sub, ipady=4)
        grid_field(form, 12, "Konversi satuan (mis. 1 dus=12 pcs)", styled_entry(form, self.v["konversi"], width=28))
        tk.Checkbutton(form, text="Barang aktif (tampil di transaksi & dashboard)", variable=self.aktif,
                       bg=T.CARD, activebackground=T.CARD, font=F(10), fg=T.TEXT,
                       selectcolor="white").grid(row=13, column=1, sticky="w", pady=px(6))
        self.info = tk.Label(self.body, text="", font=F(9), fg=T.MUTED, bg=T.CARD, anchor="w",
                             justify="left", wraplength=px(540))
        self.info.pack(fill="x", pady=(px(4), 0))
        for key in ("harga", "hpp"):
            self.v[key].trace_add("write", lambda *a: self.update_info())
        self.update_info()
        if editing and st.has_history(p["kode"]):
            note = ("Barang ini sudah memiliki transaksi. Mengubah stok awal akan menggeser seluruh "
                    "saldo; perubahan ditolak bila ada saldo yang menjadi negatif.")
            tk.Label(self.body, text=note, font=F(9), fg=T.WARN, bg=T.CARD, anchor="w", justify="left",
                     wraplength=px(540)).pack(fill="x", pady=(px(4), 0))
        self.err = tk.Label(self.body, text="", fg=T.DANGER, bg=T.CARD, font=F(9), anchor="w",
                            wraplength=px(540), justify="left")
        self.err.pack(fill="x", pady=(px(6), 0))
        actions = self.actions_bar()
        RoundButton(actions, "Batal", self.destroy, bg=T.PRIMARY_SOFT, fg=T.TEXT).pack(side="left")
        RoundButton(actions, "Simpan barang", self.save).pack(side="right")
        self.present()

    def suggest_code(self):
        if not self.kode_touched and not self.product:
            self.v["kode"].set(self.store.next_code(self.v["kategori"].get().strip()))

    def update_info(self):
        harga, hpp = parse_int(self.v["harga"].get()), parse_int(self.v["hpp"].get())
        if harga <= 0:
            self.info.configure(text="Isi harga per unit untuk melihat margin.", fg=T.MUTED)
            return
        margin = harga - hpp
        pct_m = margin / harga * 100
        color = T.SUCCESS if margin >= 0 else T.DANGER
        self.info.configure(text=f"Margin per unit {rp(margin)}  ({pct_m:.0f}% dari harga jual)", fg=color)

    def save(self):
        v = self.v
        nama = v["nama"].get().strip()
        harga, hpp = parse_int(v["harga"].get()), parse_int(v["hpp"].get())
        awal, minimum = parse_int(v["stok_awal"].get()), parse_int(v["stok_min"].get())
        if not nama:
            self.err.configure(text="Nama barang wajib diisi.")
            return
        if harga <= 0:
            self.err.configure(text="Harga per unit harus lebih dari 0.")
            return
        if hpp > harga and not messagebox.askyesno(
                "HPP tinggi", "HPP lebih besar dari harga jual, barang ini akan rugi.\nTetap simpan?",
                parent=self):
            return
        dup = [x for x in self.store.products.values() if x["nama"].lower() == nama.lower()
               and (not self.product or x["kode"] != self.product["kode"])]
        if dup:
            self.err.configure(text="Nama barang sudah dipakai barang lain.")
            return
        data = {"nama": nama, "kategori": v["kategori"].get().strip() or "Food",
                "subkategori": v["subkategori"].get().strip(), "konversi": v["konversi"].get().strip(),
                "satuan": v["satuan"].get().strip() or "pcs", "stok_awal": awal,
                "stok_min": minimum, "harga": harga, "hpp": hpp,
                "supplier": v["supplier"].get().strip(), "lokasi": v["lokasi"].get().strip(),
                "catatan": v["catatan"].get().strip(), "aktif": self.aktif.get()}
        try:
            if self.product:
                self.store.update_product(self.product["kode"], data, self.app.user)
            else:
                data["kode"] = v["kode"].get().strip().upper()
                self.store.add_product(data, self.app.user)
        except ValueError as exc:
            self.err.configure(text=str(exc))
            return
        self.on_done()
        self.destroy()


class SupplierDialog(Modal):
    """Tambah atau ubah pemasok / sumber barang."""

    def __init__(self, master, app, supplier, on_done):
        super().__init__(master, "Ubah pemasok" if supplier else "Tambah pemasok", 520, 520,
                         "Sumber barang masuk: pemasok atau distributor")
        self.app, self.supplier, self.on_done = app, supplier, on_done
        s = supplier or {}
        self.v = {k: tk.StringVar(value=s.get(k, "")) for k in ("nama", "telepon", "alamat", "produk", "catatan")}
        self.aktif = tk.BooleanVar(value=s.get("aktif", True))
        form = tk.Frame(self.body, bg=T.CARD)
        form.pack(fill="x")
        form.grid_columnconfigure(1, weight=1)
        for r, (label, key) in enumerate((("Nama pemasok", "nama"), ("Telepon", "telepon"), ("Alamat", "alamat"),
                                          ("Produk yang disuplai", "produk"), ("Catatan", "catatan"))):
            grid_field(form, r, label, styled_entry(form, self.v[key], width=28))
        tk.Checkbutton(form, text="Pemasok aktif", variable=self.aktif, bg=T.CARD, activebackground=T.CARD,
                       font=F(10), fg=T.TEXT, selectcolor="white").grid(row=5, column=1, sticky="w", pady=px(6))
        self.err = tk.Label(self.body, text="", fg=T.DANGER, bg=T.CARD, font=F(9), anchor="w")
        self.err.pack(fill="x", pady=(px(8), 0))
        actions = self.actions_bar()
        RoundButton(actions, "Batal", self.destroy, bg=T.PRIMARY_SOFT, fg=T.TEXT).pack(side="left")
        RoundButton(actions, "Simpan pemasok", self.save).pack(side="right")
        self.present()

    def save(self):
        data = {k: v.get().strip() for k, v in self.v.items()}
        if not data["nama"]:
            self.err.configure(text="Nama pemasok wajib diisi.")
            return
        for s in self.app.store.suppliers:
            if s["nama"].lower() == data["nama"].lower() and (not self.supplier or s["id"] != self.supplier["id"]):
                self.err.configure(text="Nama pemasok sudah ada.")
                return
        data["aktif"] = self.aktif.get()
        if self.supplier:
            self.app.store.update_supplier(self.supplier["id"], data, self.app.user)
        else:
            self.app.store.add_supplier(data, self.app.user)
        self.on_done()
        self.destroy()


class QuickTrxDialog(Modal):
    """Catat transaksi masuk/keluar cepat untuk satu barang."""

    def __init__(self, master, app, product, jenis, on_done):
        super().__init__(master, f"Catat barang {jenis.lower()}", 520, 640, f"{product['kode']} - {product['nama']}")
        self.app, self.store, self.product, self.on_done = app, app.store, product, on_done
        self.jenis_var = tk.StringVar(value=jenis)
        self.qty_var = tk.StringVar(value="1")
        self.alasan_var = tk.StringVar()
        self.catatan_var = tk.StringVar()
        self.supplier_var = tk.StringVar(value=product.get("supplier", ""))
        self.stok = self.store.stock_of(product["kode"])
        info = tk.Frame(self.body, bg=T.PRIMARY_SOFT)
        info.pack(fill="x")
        tk.Label(info, text=f"Stok saat ini: {num(self.stok)} {product['satuan']}", font=F(11, "bold"),
                 bg=T.PRIMARY_SOFT, fg=T.PRIMARY).pack(side="left", padx=px(12), pady=px(10))
        tk.Label(info, text=f"Minimum {num(product['stok_min'])}", font=F(9), bg=T.PRIMARY_SOFT,
                 fg=T.MUTED).pack(side="right", padx=px(12))
        form = tk.Frame(self.body, bg=T.CARD)
        form.pack(fill="x", pady=(px(10), 0))
        form.grid_columnconfigure(1, weight=1)
        seg = Segmented(form, JENIS_TRX, self.jenis_var, command=self.on_jenis, padx=18, pady=5)
        grid_field(form, 0, "Jenis transaksi", seg, ipady=0, sticky="w")
        self.date = DateField(form, self.store, on_change=self.update_after, bg=T.CARD)
        grid_field(form, 1, "Tanggal transaksi", self.date, ipady=0, sticky="w")
        qty_row = tk.Frame(form, bg=T.CARD)
        self.qty_entry = styled_entry(qty_row, self.qty_var, width=10, justify="center", font=F(12, "bold"))
        self.qty_entry.pack(side="left", ipady=px(5))
        for n in (5, 10, 25, 50):
            flat_button(qty_row, f"+{n}", lambda v=n: self.add_qty(v), bg=T.PRIMARY_SOFT, font=F(9, "bold"),
                        padx=px(8), pady=px(4)).pack(side="left", padx=(px(6), 0))
        grid_field(form, 2, f"Jumlah ({product['satuan']})", qty_row, ipady=0, sticky="w")
        self.alasan_combo = ttk.Combobox(form, textvariable=self.alasan_var, font=F(10), state="readonly")
        grid_field(form, 3, "Keterangan", self.alasan_combo, ipady=4)
        self.supplier_combo = ttk.Combobox(form, textvariable=self.supplier_var, font=F(10),
                                           values=[""] + self.store.supplier_names())
        self.supplier_lbl_row = 4
        grid_field(form, 4, "Sumber / pemasok", self.supplier_combo, ipady=4)
        grid_field(form, 5, "Catatan", styled_entry(form, self.catatan_var, width=28))
        self.after_lbl = tk.Label(self.body, text="", font=F(11, "bold"), bg=T.CARD, anchor="w")
        self.after_lbl.pack(fill="x", pady=(px(10), 0))
        self.err = tk.Label(self.body, text="", fg=T.DANGER, bg=T.CARD, font=F(9), anchor="w",
                            wraplength=px(460), justify="left")
        self.err.pack(fill="x", pady=(px(4), 0))
        actions = self.actions_bar()
        RoundButton(actions, "Batal", self.destroy, bg=T.PRIMARY_SOFT, fg=T.TEXT).pack(side="left")
        RoundButton(actions, "Simpan transaksi", self.save, bg=T.SUCCESS).pack(side="right")
        self.qty_var.trace_add("write", lambda *a: self.update_after())
        self.on_jenis()
        self.present()
        self.qty_entry.focus_set()
        self.qty_entry.select_range(0, "end")

    def add_qty(self, n):
        self.qty_var.set(str(parse_int(self.qty_var.get()) + n))

    def on_jenis(self):
        masuk = self.jenis_var.get() == "Masuk"
        values = ALASAN_MASUK if masuk else ALASAN_KELUAR
        self.alasan_combo.configure(values=values)
        self.alasan_var.set(values[0])
        self.supplier_combo.configure(state="normal" if masuk else "disabled")
        self.update_after()

    def update_after(self):
        if not hasattr(self, "after_lbl"):
            return
        qty = parse_int(self.qty_var.get())
        sign = 1 if self.jenis_var.get() == "Masuk" else -1
        after = self.stok + sign * qty
        color = T.DANGER if after < 0 else (T.WARN if after <= self.product["stok_min"] else T.SUCCESS)
        self.after_lbl.configure(text=f"Stok setelah transaksi: {num(after)} {self.product['satuan']}", fg=color)

    def save(self):
        qty = parse_int(self.qty_var.get())
        if qty <= 0:
            self.err.configure(text="Jumlah harus lebih dari 0.")
            return
        if not self.date.valid():
            self.err.configure(text="Tanggal tidak valid atau berada di masa depan.")
            return
        jenis = self.jenis_var.get()
        try:
            self.store.add_transactions(
                [{"kode": self.product["kode"], "jumlah": qty}], self.date.iso(), jenis,
                self.alasan_var.get(), catatan=self.catatan_var.get().strip(),
                supplier=self.supplier_var.get().strip() if jenis == "Masuk" else "", user=self.app.user)
        except ValueError as exc:
            self.err.configure(text=str(exc))
            return
        self.destroy()
        if self.on_done:
            self.on_done()


class TrxEditDialog(Modal):
    """Ubah transaksi yang sudah tercatat (hanya Admin)."""

    def __init__(self, master, app, trx, on_done):
        super().__init__(master, "Ubah transaksi", 500, 560, f"{trx['id']}  •  {trx['kode']} {trx['nama']}")
        self.app, self.store, self.trx, self.on_done = app, app.store, trx, on_done
        self.qty_var = tk.StringVar(value=str(trx["jumlah"]))
        self.catatan_var = tk.StringVar(value=trx.get("catatan", ""))
        self.alasan_var = tk.StringVar(value=trx["alasan"])
        self.supplier_var = tk.StringVar(value=trx.get("supplier", ""))
        form = tk.Frame(self.body, bg=T.CARD)
        form.pack(fill="x")
        form.grid_columnconfigure(1, weight=1)
        tk.Label(form, text=f"Jenis: {trx['jenis']}", font=F(10, "bold"), bg=T.CARD,
                 fg=T.SUCCESS if trx["jenis"] == "Masuk" else T.PRIMARY).grid(row=0, column=0, columnspan=2,
                                                                              sticky="w", pady=(0, px(6)))
        self.date = DateField(form, self.store, value=parse_date(trx["tanggal"]), bg=T.CARD)
        grid_field(form, 1, "Tanggal transaksi", self.date, ipady=0, sticky="w")
        grid_field(form, 2, "Jumlah", styled_entry(form, self.qty_var, width=12, justify="center"), sticky="w")
        values = ALASAN_MASUK if trx["jenis"] == "Masuk" else ALASAN_KELUAR
        grid_field(form, 3, "Keterangan", ttk.Combobox(form, textvariable=self.alasan_var, values=values,
                                                        state="readonly", font=F(10)), ipady=4)
        if trx["jenis"] == "Masuk":
            grid_field(form, 4, "Sumber / pemasok", ttk.Combobox(
                form, textvariable=self.supplier_var, values=[""] + self.store.supplier_names(), font=F(10)),
                ipady=4)
        grid_field(form, 5, "Catatan", styled_entry(form, self.catatan_var, width=28))
        tk.Label(self.body, text=f"Dicatat oleh {trx.get('user', '-')} pada {trx.get('waktu', '-')}."
                 + (f"  Sudah diubah {trx['edit_count']}x." if trx.get("edit_count") else ""),
                 font=F(9), fg=T.MUTED, bg=T.CARD, anchor="w", wraplength=px(440),
                 justify="left").pack(fill="x", pady=(px(8), 0))
        self.err = tk.Label(self.body, text="", fg=T.DANGER, bg=T.CARD, font=F(9), anchor="w",
                            wraplength=px(440), justify="left")
        self.err.pack(fill="x", pady=(px(6), 0))
        actions = self.actions_bar()
        RoundButton(actions, "Batal", self.destroy, bg=T.PRIMARY_SOFT, fg=T.TEXT).pack(side="left")
        RoundButton(actions, "Simpan perubahan", self.save).pack(side="right")
        self.present()

    def save(self):
        qty = parse_int(self.qty_var.get())
        if qty <= 0:
            self.err.configure(text="Jumlah harus lebih dari 0.")
            return
        if not self.date.valid():
            self.err.configure(text="Tanggal tidak valid atau berada di masa depan.")
            return
        changes = {"tanggal": self.date.iso(), "jumlah": qty, "alasan": self.alasan_var.get(),
                   "catatan": self.catatan_var.get().strip()}
        if self.trx["jenis"] == "Masuk":
            changes["supplier"] = self.supplier_var.get().strip()
        try:
            self.store.update_transaction(self.trx["id"], self.app.user, **changes)
        except ValueError as exc:
            self.err.configure(text=str(exc))
            return
        self.destroy()
        self.on_done()


class TrxDetailDialog(Modal):
    """Rincian satu transaksi dengan aksi ubah dan batalkan."""

    def __init__(self, master, app, trx, on_change):
        super().__init__(master, "Rincian transaksi", 520, 640, trx["id"])
        self.app, self.store, self.trx, self.on_change = app, app.store, trx, on_change
        p = self.store.products.get(trx["kode"], {})
        rows = [("Barang", f"{trx['kode']} - {trx['nama']}"), ("Kategori", p.get("kategori", "-")),
                ("Tanggal", f"{tgl_panjang(parse_date(trx['tanggal']))}  (Hari ke-{self.store.observation_day(trx['tanggal'])})"),
                ("Jenis", trx["jenis"]), ("Jumlah", f"{num(trx['jumlah'])} {trx.get('satuan', '')}"),
                ("Harga per unit", rp(trx["harga"])), ("Nilai transaksi", rp(trx["jumlah"] * trx["harga"])),
                ("Keterangan", trx["alasan"]), ("Sumber / pemasok", trx.get("supplier") or "-"),
                ("Referensi", trx.get("ref") or "-"), ("Catatan", trx.get("catatan") or "-"),
                ("Dicatat oleh", f"{trx.get('user', '-')}  •  {trx.get('waktu', '-')}"),
                ("Status", trx["status"])]
        if trx["status"] != "Aktif":
            rows.append(("Dibatalkan", f"{trx.get('dibatalkan_oleh', '-')}  •  {trx.get('dibatalkan_waktu', '-')}"))
            if trx.get("alasan_batal"):
                rows.append(("Alasan batal", trx["alasan_batal"]))
        if trx.get("edit_count"):
            rows.append(("Diubah", f"{trx['edit_count']}x, terakhir {trx.get('diubah', '-')}"))
        grid = tk.Frame(self.body, bg=T.CARD)
        grid.pack(fill="x")
        grid.columnconfigure(1, weight=1)
        for r, (k, v) in enumerate(rows):
            tk.Label(grid, text=k, font=F(9), fg=T.MUTED, bg=T.CARD, anchor="w").grid(
                row=r, column=0, sticky="nw", pady=px(3), padx=(0, px(16)))
            color = T.TEXT
            if k == "Jenis":
                color = T.SUCCESS if v == "Masuk" else T.PRIMARY
            if k == "Status":
                color = T.SUCCESS if v == "Aktif" else T.DANGER
            tk.Label(grid, text=v, font=F(10, "bold"), fg=color, bg=T.CARD, anchor="w", justify="left",
                     wraplength=px(300)).grid(row=r, column=1, sticky="w", pady=px(3))
        actions = self.actions_bar()
        RoundButton(actions, "Tutup", self.destroy, bg=T.PRIMARY_SOFT, fg=T.TEXT).pack(side="right")
        if trx["status"] == "Aktif":
            if app.can("ubah_trx"):
                RoundButton(actions, "Ubah", self.edit, bg=T.ACCENT).pack(side="left")
            if app.can("batal_trx"):
                RoundButton(actions, "Batalkan", self.void, bg=T.DANGER).pack(side="left", padx=px(6))
        self.present()

    def edit(self):
        self.destroy()
        TrxEditDialog(self.master, self.app, self.trx, self.on_change)

    def void(self):
        def do(reason):
            ok, msg = self.store.void_transaction(self.trx["id"], self.app.user, reason)
            Toast.show(self.master, msg, "success" if ok else "error", ms=4200)
            if ok:
                self.on_change()

        PromptDialog(self, "Batalkan transaksi",
                     f"Batalkan {self.trx['id']} ({self.trx['jenis']} {num(self.trx['jumlah'])} "
                     f"{self.trx['nama']})?\nSaldo stok akan dikoreksi otomatis.",
                     lambda v: (do(v), self.destroy()), ok_text="Batalkan transaksi", danger=True,
                     input_label="Alasan pembatalan (opsional)", height=330)


class ImportDialog(Modal):
    """Impor data barang atau transaksi dari berkas CSV."""

    def __init__(self, master, app, on_done):
        super().__init__(master, "Impor data CSV", 640, 640, "Format kolom mengikuti formulir observasi")
        self.app, self.store, self.on_done = app, app.store, on_done
        self.kind = tk.StringVar(value="Barang")
        self.path = tk.StringVar()
        self.update_existing = tk.BooleanVar(value=False)
        tk.Label(self.body, text="Jenis data yang diimpor", font=F(10, "bold"), bg=T.CARD, fg=T.TEXT,
                 anchor="w").pack(fill="x")
        Segmented(self.body, ["Barang", "Transaksi"], self.kind, command=self.on_kind, padx=18).pack(
            anchor="w", pady=(px(6), px(10)))
        self.help = tk.Label(self.body, text="", font=F(9), fg=T.MUTED, bg=T.CARD, justify="left", anchor="w",
                             wraplength=px(580))
        self.help.pack(fill="x")
        row = tk.Frame(self.body, bg=T.CARD)
        row.pack(fill="x", pady=(px(10), 0))
        styled_entry(row, self.path, width=40).pack(side="left", fill="x", expand=True, ipady=px(6))
        RoundButton(row, "Pilih berkas", self.browse, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=14, pady=7).pack(
            side="left", padx=(px(8), 0))
        self.chk = tk.Checkbutton(self.body, text="Perbarui barang bila kode sudah ada", variable=self.update_existing,
                                  bg=T.CARD, activebackground=T.CARD, font=F(10), fg=T.TEXT, selectcolor="white")
        self.chk.pack(anchor="w", pady=(px(8), 0))
        tk.Label(self.body, text="Hasil impor", font=F(10, "bold"), bg=T.CARD, fg=T.TEXT, anchor="w").pack(
            fill="x", pady=(px(10), px(4)))
        wrap = tk.Frame(self.body, bg=T.CARD, highlightthickness=1, highlightbackground=T.BORDER)
        wrap.pack(fill="both", expand=True)
        self.result = tk.Text(wrap, font=(T.MONO, 9), bg=T.INPUT, fg=T.TEXT, insertbackground=T.TEXT, bd=0, relief="flat", height=8,
                              padx=px(10), pady=px(8), wrap="word")
        self.result.pack(fill="both", expand=True)
        self.result.configure(state="disabled")
        actions = self.actions_bar()
        RoundButton(actions, "Tutup", self.destroy, bg=T.PRIMARY_SOFT, fg=T.TEXT).pack(side="left")
        RoundButton(actions, "Simpan templat", self.save_template, bg=T.PRIMARY_SOFT, fg=T.TEXT).pack(
            side="left", padx=px(6))
        RoundButton(actions, "Impor sekarang", self.run, bg=T.SUCCESS).pack(side="right")
        self.on_kind()
        self.present()

    def on_kind(self):
        if self.kind.get() == "Barang":
            self.help.configure(text="Kolom: Kode Barang, Nama Barang/Produk, Kategori, Satuan, Stok Awal, "
                                     "Stok Minimum, Harga per Unit (opsional: HPP, Lokasi). Kode kosong akan dibuat otomatis.")
            self.chk.configure(state="normal")
        else:
            self.help.configure(text="Kolom: Tanggal Transaksi (TTTT-BB-HH atau 'Hari ke-N'), Kode Barang, "
                                     "Jenis Transaksi (Masuk/Keluar), Jumlah Transaksi, Keterangan. Transaksi "
                                     "keluar yang membuat stok negatif akan ditolak.")
            self.chk.configure(state="disabled")

    def browse(self):
        path = filedialog.askopenfilename(parent=self, filetypes=[("File CSV", "*.csv"), ("Semua file", "*.*")])
        if path:
            self.path.set(path)

    def write_result(self, text):
        self.result.configure(state="normal")
        self.result.delete("1.0", "end")
        self.result.insert("1.0", text)
        self.result.configure(state="disabled")

    def save_template(self):
        if self.kind.get() == "Barang":
            headers = ["Kode Barang", "Nama Barang/Produk", "Kategori", "Satuan", "Stok Awal", "Stok Minimum",
                       "Harga per Unit", "HPP", "Lokasi"]
            rows = [["FOD031", "Contoh barang baru (hapus baris ini)", "Food", "pcs", 50, 10, 9000, 5000, "Rak E1"]]
            name = "templat_barang.csv"
        else:
            headers = ["Tanggal Transaksi", "Kode Barang", "Jenis Transaksi", "Jumlah Transaksi", "Keterangan"]
            rows = [["Hari ke-1", "BH001", "Keluar", 15, "Penjualan"], ["Hari ke-2", "BH001", "Masuk", 40, "Pembelian"]]
            name = "templat_transaksi.csv"
        if export_csv(self, name, headers, rows):
            Toast.show(self, "Templat disimpan", "success")

    def run(self):
        path = self.path.get().strip()
        if not path or not os.path.exists(path):
            self.write_result("Pilih berkas CSV terlebih dahulu.")
            return
        try:
            if self.kind.get() == "Barang":
                ok, fail, msgs = self.store.import_products_csv(path, self.update_existing.get(), self.app.user)
            else:
                ok, fail, msgs = self.store.import_transactions_csv(path, self.app.user)
        except (OSError, UnicodeDecodeError, csv.Error) as exc:
            self.write_result(f"Berkas tidak dapat dibaca: {exc}")
            return
        lines = [f"Berhasil : {ok} baris", f"Gagal    : {fail} baris", ""]
        lines += msgs[:60]
        if len(msgs) > 60:
            lines.append(f"... dan {len(msgs) - 60} pesan lainnya")
        self.write_result("\n".join(lines))
        if ok:
            self.on_done()


class UserDialog(Modal):
    """Tambah atau ubah pengguna aplikasi."""

    def __init__(self, master, app, user, on_done):
        super().__init__(master, "Ubah pengguna" if user else "Tambah pengguna", 500, 520,
                         "Admin: akses penuh  •  Staf: akses operasional")
        self.app, self.user, self.on_done = app, user, on_done
        u = user or {}
        self.v = {"username": tk.StringVar(value=u.get("username", "")),
                  "nama": tk.StringVar(value=u.get("nama", "")),
                  "role": tk.StringVar(value=u.get("role", "Staf")),
                  "password": tk.StringVar()}
        self.aktif = tk.BooleanVar(value=u.get("aktif", True))
        form = tk.Frame(self.body, bg=T.CARD)
        form.pack(fill="x")
        form.grid_columnconfigure(1, weight=1)
        grid_field(form, 0, "Nama pengguna", styled_entry(form, self.v["username"], width=26,
                                                          state="disabled" if user else "normal"))
        grid_field(form, 1, "Nama lengkap", styled_entry(form, self.v["nama"], width=26))
        grid_field(form, 2, "Peran", ttk.Combobox(form, textvariable=self.v["role"], values=ROLES,
                                                   state="readonly", font=F(10)), ipady=4)
        if not user:
            grid_field(form, 3, "Kata sandi", styled_entry(form, self.v["password"], width=26, show="•"))
        tk.Checkbutton(form, text="Akun aktif", variable=self.aktif, bg=T.CARD, activebackground=T.CARD,
                       font=F(10), fg=T.TEXT, selectcolor="white").grid(row=4, column=1, sticky="w", pady=px(6))
        self.err = tk.Label(self.body, text="", fg=T.DANGER, bg=T.CARD, font=F(9), anchor="w",
                            wraplength=px(440), justify="left")
        self.err.pack(fill="x", pady=(px(8), 0))
        actions = self.actions_bar()
        RoundButton(actions, "Batal", self.destroy, bg=T.PRIMARY_SOFT, fg=T.TEXT).pack(side="left")
        RoundButton(actions, "Simpan", self.save).pack(side="right")
        self.present()

    def save(self):
        try:
            if self.user:
                self.app.store.update_user(self.user["username"], {
                    "nama": self.v["nama"].get(), "role": self.v["role"].get(), "aktif": self.aktif.get()},
                    self.app.user)
            else:
                self.app.store.add_user({"username": self.v["username"].get(), "nama": self.v["nama"].get(),
                                         "role": self.v["role"].get(), "password": self.v["password"].get()},
                                        self.app.user)
        except ValueError as exc:
            self.err.configure(text=str(exc))
            return
        self.on_done()
        self.destroy()


# ==============================================================================
#  HALAMAN LOGIN
# ==============================================================================
class LoginPage(tk.Frame):
    MAX_TRY = 5
    LOCK_SEC = 30

    def __init__(self, master, app):
        super().__init__(master, bg=T.PRIMARY)
        self.app = app
        self.fails = 0
        self.locked_until = 0.0
        self.mascot_img = None
        self.canvas = tk.Canvas(self, highlightthickness=0, bg=T.PRIMARY)
        self.canvas.pack(fill="both", expand=True)
        self.canvas.bind("<Configure>", self.draw_background)
        self.user_var = tk.StringVar(value="admin")
        self.pwd_var = tk.StringVar()
        self.build_card()

    def draw_background(self, _=None):
        w, h = self.canvas.winfo_width(), self.canvas.winfo_height()
        self.canvas.delete("bg")
        bands = gradient_colors(["#06793A", "#0B9A4A", "#7FB52A"], 90)
        bh = h / float(len(bands))
        for i, col in enumerate(bands):
            self.canvas.create_rectangle(0, i * bh, w, (i + 1) * bh + 2, fill=col, outline="", tags="bg")
        layers = [(-0.8, -0.6, 1.4, 1.1, "#12A653"), (-0.6, -0.5, 1.0, 0.8, "#3DB54A"),
                  (-0.4, -0.4, 0.65, 0.5, "#8CC63F"), (-0.25, -0.25, 0.35, 0.25, "#C5DD6B")]
        for x1, y1, x2, y2, color in layers:
            self.canvas.create_oval(w * x1, h * y1, w * x2, h * y2, fill=color, outline="", tags="bg")
        self.canvas.tag_lower("bg")

    def build_card(self):
        self.card = tk.Frame(self.canvas, bg=T.CARD, highlightthickness=0)
        self.card.place(relx=0.5, rely=0.5, anchor="center")

        self.login_logo = sakinah_logo("plate", px(300))
        feats = ("Stok awal, masuk, keluar & saldo otomatis", "Kartu stok dan stock opname",
                 "Peringatan stok minimum & pesan ulang", "Analisis ABC, perputaran, peramalan",
                 "Laporan & ekspor sesuai formulir observasi")

        def decorate(cv, w, h):
            lh = self.login_logo.height() if self.login_logo else px(60)
            total = lh + px(46) + len(feats) * px(30)
            y0 = max(px(20), (h - total) // 2)
            if self.login_logo:
                cv.create_image(w // 2, y0 + lh // 2, image=self.login_logo, tags="deco")
            y = y0 + lh + px(30)
            cv.create_text(w // 2, y, text="Inventory Management System", fill="#F1F8D8",
                           font=F(12, "bold"), tags="deco")
            cv.create_line(px(40), y + px(20), w - px(40), y + px(20), fill="#8FE0AC", tags="deco")
            for i, text in enumerate(feats):
                cv.create_text(px(40), y + px(50) + i * px(30), text="✓  " + text, fill="#EEF9F0",
                               font=F(10), anchor="w", tags="deco")

        left = GradientCanvas(self.card, ["#05662E", "#0B9A4A", "#7FB52A"], vertical=True,
                              decorate=decorate, width=px(340), height=px(470))
        left.pack(side="left", fill="y")

        right = tk.Frame(self.card, bg=T.CARD)
        right.pack(side="left", fill="both", expand=True)
        form = tk.Frame(right, bg=T.CARD)
        form.pack(padx=px(46), pady=px(40))
        tk.Label(form, text="Selamat datang", font=F(20, "bold"), fg=T.TEXT, bg=T.CARD, anchor="w").pack(fill="x")
        tk.Label(form, text="Masuk untuk mengelola persediaan", font=F(10), fg=T.MUTED, bg=T.CARD,
                 anchor="w").pack(fill="x", pady=(px(2), px(24)))

        tk.Label(form, text="Nama pengguna", font=F(10, "bold"), fg=T.TEXT, bg=T.CARD, anchor="w").pack(fill="x")
        self.entry_name = styled_entry(form, self.user_var, width=32, font=F(11))
        self.entry_name.pack(fill="x", ipady=px(8), pady=(px(5), px(14)))

        tk.Label(form, text="Kata sandi", font=F(10, "bold"), fg=T.TEXT, bg=T.CARD, anchor="w").pack(fill="x")
        pwd_row = tk.Frame(form, bg=T.CARD)
        pwd_row.pack(fill="x", pady=(px(5), 0))
        self.entry_pwd = styled_entry(pwd_row, self.pwd_var, width=28, font=F(11), show="•")
        self.entry_pwd.pack(side="left", fill="x", expand=True, ipady=px(8))
        self.eye = flat_button(pwd_row, "Lihat", self.toggle_pwd, bg=T.PRIMARY_SOFT, font=F(9, "bold"),
                               padx=px(12), pady=px(9))
        self.eye.pack(side="left", padx=(px(6), 0))
        self.entry_pwd.bind("<Return>", self.submit)
        self.entry_name.bind("<Return>", lambda e: self.entry_pwd.focus_set())

        self.msg = tk.Label(form, text="", font=F(9), fg=T.DANGER, bg=T.CARD, anchor="w", justify="left")
        self.msg.pack(fill="x", pady=(px(8), px(8)))
        self.btn = RoundButton(form, "Masuk ke aplikasi", self.submit, font=F(11, "bold"), pady=12,
                               width=px(340))
        self.btn.pack(fill="x")
        tk.Label(form, text=f"Versi {APP_VERSION}   •   F11 untuk layar penuh", font=F(8),
                 fg=T.SUBTLE, bg=T.CARD).pack(pady=(px(18), 0))
        self.entry_pwd.focus_set()

    def toggle_pwd(self):
        hidden = self.entry_pwd.cget("show") != ""
        self.entry_pwd.configure(show="" if hidden else "•")
        self.eye.configure(text="Sembunyi" if hidden else "Lihat")

    def shake(self):
        for i, dx in enumerate((-12, 12, -8, 8, -3, 3, 0)):
            self.after(i * 35, lambda d=dx: self.card.place_configure(x=d))

    def submit(self, _=None):
        if self.locked_until - time.time() > 0:
            return
        username = (self.user_var.get() or "").strip().lower()
        password = self.pwd_var.get()
        user = None
        # Pemulihan: bila akun admin hilang dari data, sandi awal membuatnya kembali.
        # Selain itu semua login diperiksa terhadap hash sandi yang tersimpan.
        if username == "admin" and password == DEFAULT_PASSWORD and self.app.store.find_user("admin") is None:
            user = {"username": "admin", "nama": "Administrator", "role": "Admin",
                    "aktif": True, "password_hash": hash_pw(password),
                    "dibuat": now_str(), "terakhir_masuk": now_str()}
            self.app.store.users.append(user)
            self.app.store.log_event("admin", "Masuk", "Akun admin dipulihkan dengan sandi awal")
            self.app.store.save()
        else:
            user = self.app.store.authenticate(username, password)
        if user:
            self.app.show_main(user)
            return
        self.fails += 1
        self.pwd_var.set("")
        self.shake()
        if self.fails >= self.MAX_TRY:
            self.locked_until = time.time() + self.LOCK_SEC
            self.fails = 0
            self.btn.set_enabled(False)
            self.countdown()
        else:
            left = self.MAX_TRY - self.fails
            self.msg.configure(text=f"Nama pengguna atau sandi salah. Sisa percobaan: {left}.")

    def countdown(self):
        remaining = int(self.locked_until - time.time())
        if remaining <= 0:
            self.msg.configure(text="")
            self.btn.set_enabled(True)
            self.entry_pwd.focus_set()
            return
        self.msg.configure(text=f"Terlalu banyak percobaan. Coba lagi dalam {remaining} detik.")
        self.after(500, self.countdown)


# ==============================================================================
#  HALAMAN DASHBOARD
# ==============================================================================
class DashboardPage(tk.Frame):
    title = "Dashboard"
    subtitle = "Ringkasan persediaan, pergerakan stok, dan peringatan"

    def __init__(self, master, app):
        super().__init__(master, bg=T.BG)
        self.app, self.store = app, app.store
        self.range_var = tk.StringVar(value="14 Hari")
        self._banner_logo = sakinah_logo("plate", px(120))

        def _banner(cv, w, h):
            cv.create_text(px(26), h // 2 - px(12), text="Selamat datang di Sakinah Mart", anchor="w",
                           fill="white", font=F(15, "bold"), tags="deco")
            cv.create_text(px(26), h // 2 + px(14), anchor="w", fill="#F1F8D8", font=F(10), tags="deco",
                           text="Pantau stok, transaksi, dan analisis persediaan minimarket dalam satu tempat")
            if self._banner_logo:
                cv.create_image(w - px(26), h // 2, image=self._banner_logo, anchor="e", tags="deco")

        GradientCanvas(self, BRAND_GRADIENT, decorate=_banner, height=px(84)).pack(side="top", fill="x")
        self.scroll = ScrollFrame(self, bg=T.BG)
        self.scroll.pack(fill="both", expand=True)
        body = self.scroll.inner
        pad = px(22)
        for c in range(4):
            body.columnconfigure(c, weight=1, uniform="dash")

        top = tk.Frame(body, bg=T.BG)
        top.grid(row=0, column=0, columnspan=4, sticky="ew", padx=pad, pady=(px(18), px(4)))
        self.date_lbl = tk.Label(top, text="", font=F(11), fg=T.MUTED, bg=T.BG)
        self.date_lbl.pack(side="left")
        Segmented(top, ["7 Hari", "14 Hari", "30 Hari", "Observasi"], self.range_var, command=self.refresh,
                  bg=T.BG, normal_bg="#E6F1E8").pack(side="right")
        tk.Label(top, text="Rentang grafik", font=F(9), fg=T.MUTED, bg=T.BG).pack(side="right", padx=px(10))

        specs1 = [("🛒", "Barang aktif", T.PRIMARY, T.PRIMARY_SOFT, lambda: app.go("barang")),
                  ("📦", "Total stok", T.INFO, T.INFO_SOFT, lambda: app.go("barang")),
                  ("💰", "Nilai persediaan", T.SUCCESS, T.SUCCESS_SOFT, lambda: app.go("laporan")),
                  ("⚠️", "Stok menipis / habis", T.WARN, T.WARN_SOFT, lambda: app.go("analisis"))]
        specs2 = [("📥", "Total transaksi masuk", T.SUCCESS, T.SUCCESS_SOFT, lambda: app.go("riwayat")),
                  ("📤", "Total transaksi keluar", T.PRIMARY, T.PRIMARY_SOFT, lambda: app.go("riwayat")),
                  ("🧾", "Total transaksi", T.INFO, T.INFO_SOFT, lambda: app.go("riwayat")),
                  ("📅", "Hari observasi", T.VIOLET, T.VIOLET_SOFT, lambda: app.go("pengaturan"))]
        self.kpis = []
        for r, specs in ((1, specs1), (2, specs2)):
            for i, (icon, title, accent, soft, cmd) in enumerate(specs):
                card = KpiCard(body, icon, title, accent, soft, command=cmd)
                card.grid(row=r, column=i, sticky="nsew",
                          padx=(pad if i == 0 else px(7), pad if i == 3 else px(7)), pady=px(7))
                self.kpis.append(card)

        self.ch_trend = ChartCard(body, "Pergerakan stok harian", "Batang: masuk & keluar  •  Garis: total saldo stok")
        self.ch_trend.grid(row=3, column=0, columnspan=3, sticky="nsew", padx=(pad, px(7)), pady=px(7))
        self.ch_status = ChartCard(body, "Status stok", "Jumlah barang aktif per status")
        self.ch_status.grid(row=3, column=3, sticky="nsew", padx=(px(7), pad), pady=px(7))
        self.ch_level = ChartCard(body, "Stok vs stok minimum", "Garis hitam = batas stok minimum", height=300)
        self.ch_level.grid(row=4, column=0, columnspan=2, sticky="nsew", padx=(pad, px(7)), pady=px(7))
        self.ch_top = ChartCard(body, "Barang paling banyak keluar", "Total unit keluar pada rentang grafik",
                                height=300)
        self.ch_top.grid(row=4, column=2, columnspan=2, sticky="nsew", padx=(px(7), pad), pady=px(7))

        alert = card_frame(body)
        alert.grid(row=5, column=0, columnspan=2, sticky="nsew", padx=(pad, px(7)), pady=px(7))
        head = tk.Frame(alert, bg=T.CARD)
        head.pack(fill="x", padx=px(16), pady=(px(14), 0))
        section_title(head, "Perlu perhatian", size=11).pack(side="left")
        flat_button(head, "Lihat analisis", lambda: app.go("analisis"), bg=T.CARD, fg=T.PRIMARY,
                    font=F(9, "bold")).pack(side="right")
        muted_label(alert, "Stok ≤ minimum, atau di bawah titik pesan ulang (ROP) sehingga perlu dipesan ulang").pack(anchor="w", padx=px(16))
        self.alert_box = tk.Frame(alert, bg=T.CARD)
        self.alert_box.pack(fill="both", expand=True, padx=px(16), pady=(px(8), px(14)))

        self.ch_value = ChartCard(body, "Komposisi nilai persediaan", "Stok x harga per unit", height=260)
        self.ch_value.grid(row=5, column=2, columnspan=2, sticky="nsew", padx=(px(7), pad), pady=px(7))

        recent = card_frame(body)
        recent.grid(row=6, column=0, columnspan=4, sticky="nsew", padx=pad, pady=(px(7), px(22)))
        head = tk.Frame(recent, bg=T.CARD)
        head.pack(fill="x", padx=px(16), pady=(px(14), px(8)))
        section_title(head, "Transaksi terbaru", size=11).pack(side="left")
        flat_button(head, "Lihat semua", lambda: app.go("riwayat"), bg=T.CARD, fg=T.PRIMARY,
                    font=F(9, "bold")).pack(side="right")
        wrap, self.tree = make_tree(recent, [
            ("id", "No. transaksi", 140, "w"), ("tgl", "Tanggal", 100, "center"), ("hari", "Hari ke-", 70, "center"),
            ("barang", "Barang", 230, "w"), ("jenis", "Jenis", 80, "center"), ("qty", "Jumlah", 80, "e"),
            ("alasan", "Keterangan", 140, "w"), ("user", "Petugas", 90, "center")], height=8)
        wrap.pack(fill="x", padx=px(16), pady=(0, px(16)))
        self.tree.bind("<Double-1>", lambda e: self.open_trx())

    # ---------- data rentang ----------
    def range_dates(self):
        today = ref_today()
        sel = self.range_var.get()
        if sel == "Observasi":
            start = min(self.store.observation_start(), today)
        else:
            start = today - dt.timedelta(days=int(sel.split()[0]) - 1)
        return start, today

    def total_stock_by_day(self, start, end):
        """Total saldo stok (semua barang aktif) pada akhir tiap hari dalam rentang."""
        active = {k for k, p in self.store.products.items() if p.get("aktif", True)}
        total = sum(self.store.stock_of(k) for k in active)
        net_after = defaultdict(int)
        for t in self.store.transactions:
            if t["status"] == "Aktif" and t["kode"] in active and t["tanggal"] > start.isoformat():
                net_after[t["tanggal"]] += t["jumlah"] if t["jenis"] == "Masuk" else -t["jumlah"]
        out, cur = [], total
        # mundur dari hari ini
        future = sum(v for d, v in net_after.items() if d > end.isoformat())
        cur -= future
        days = []
        d = end
        while d >= start:
            days.append(d)
            d -= dt.timedelta(days=1)
        for d in days:
            out.append((d, cur))
            cur -= net_after.get(d.isoformat(), 0)
        out.reverse()
        return [v for _, v in out]

    # ---------- gambar ----------
    def draw_trend(self, fig):
        start, end = self.range_dates()
        rows = self.store.range_series(start, end)
        ax = fig.add_subplot(111)
        style_axes(ax)
        x = list(range(len(rows)))
        n = max(1, len(rows))
        width = 0.38 if n <= 31 else 0.8
        ax.bar([i - width / 2 for i in x], [r[1] for r in rows], width=width, color=T.SUCCESS, label="Masuk", zorder=2)
        ax.bar([i + width / 2 for i in x], [r[2] for r in rows], width=width, color=T.PRIMARY, label="Keluar", zorder=2)
        step = 1 if n <= 14 else (2 if n <= 31 else 5)
        ax.set_xticks(x[::step])
        ax.set_xticklabels([f"{r[0].day} {BULAN_PENDEK[r[0].month - 1]}" for r in rows][::step],
                           fontsize=7, rotation=0 if n <= 10 else 45)
        ax.grid(axis="y", color="#E4F0E7", zorder=0)
        ax.set_ylabel("Unit", fontsize=8, color=T.MUTED)
        ax2 = ax.twinx()
        saldo = self.total_stock_by_day(start, end)
        if len(saldo) == len(rows):
            ax2.plot(x, saldo, color=T.INFO, marker="o", markersize=3, linewidth=1.8, label="Total saldo", zorder=3)
        for side in ("top", "left"):
            ax2.spines[side].set_visible(False)
        ax2.spines["right"].set_color(T.BORDER)
        ax2.tick_params(colors=T.INFO, labelsize=8)
        h1, l1 = ax.get_legend_handles_labels()
        h2, l2 = ax2.get_legend_handles_labels()
        ax.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8, frameon=False, ncol=3)

    def draw_status(self, fig):
        ax = fig.add_subplot(111)
        counts = self.store.status_counts()
        total = sum(counts.values())
        if not total:
            note_axes(ax, "Belum ada barang aktif")
            return
        names = [k for k, v in counts.items() if v]
        vals = [counts[k] for k in names]
        colors = [STATUS_STYLE[k][0] for k in names]
        wedges, _t, autos = ax.pie(vals, colors=colors, startangle=90, counterclock=False,
                                   autopct=lambda p: f"{int(round(p * total / 100))}", pctdistance=0.78,
                                   wedgeprops=dict(width=0.42, edgecolor="white", linewidth=2))
        for a in autos:
            a.set_color("white")
            a.set_fontsize(9)
            a.set_fontweight("bold")
        ax.text(0, 0, f"{total}\nbarang", ha="center", va="center", fontsize=11, color=T.TEXT, fontweight="bold")
        ax.legend(wedges, names, loc="lower center", ncol=2, fontsize=8, frameon=False, bbox_to_anchor=(0.5, -0.12))
        ax.set_aspect("equal")

    def draw_level(self, fig):
        ax = fig.add_subplot(111)
        style_axes(ax)
        prods = self.store.sorted_products(active_only=True)[:14][::-1]
        if not prods:
            note_axes(ax, "Belum ada barang")
            return
        names = [trunc(p["nama"], 26) for p in prods]
        stoks = [self.store.stock_of(p["kode"]) for p in prods]
        mins = [p["stok_min"] for p in prods]
        colors = [STATUS_STYLE[stock_status(s, m)][0] for s, m in zip(stoks, mins)]
        y = list(range(len(prods)))
        ax.barh(y, stoks, color=colors, height=0.6, zorder=2)
        ax.scatter(mins, y, marker="|", s=260, color="#0F3D20", zorder=3, linewidths=2)
        ax.set_yticks(y)
        ax.set_yticklabels(names, fontsize=8, color=T.TEXT)
        ax.grid(axis="x", color="#E4F0E7", zorder=0)
        peak = max(stoks + mins + [1])
        for yi, s in zip(y, stoks):
            ax.text(s + peak * 0.01, yi, num(s), va="center", fontsize=8, color=T.TEXT, fontweight="bold")
        ax.set_xlim(0, peak * 1.15)

    def draw_top(self, fig):
        ax = fig.add_subplot(111)
        style_axes(ax)
        start, end = self.range_dates()
        agg = self.store.out_by_product(start, end)
        top = sorted(agg.items(), key=lambda kv: kv[1][0], reverse=True)[:8][::-1]
        if not top:
            note_axes(ax, "Belum ada transaksi keluar")
            return
        names = [trunc(self.store.products[k]["nama"], 26) if k in self.store.products else k for k, _ in top]
        vals = [v[0] for _, v in top]
        colors = [T.ACCENT] * len(top)
        colors[-1] = T.PRIMARY
        bars = ax.barh(names, vals, color=colors, height=0.6, zorder=2)
        ax.grid(axis="x", color="#E4F0E7", zorder=0)
        ax.tick_params(axis="y", labelsize=8, colors=T.TEXT)
        for rect, val in zip(bars, vals):
            ax.text(val + max(vals) * 0.01, rect.get_y() + rect.get_height() / 2, num(val), va="center",
                    fontsize=8, color=T.TEXT, fontweight="bold")
        ax.set_xlim(0, max(vals) * 1.15)

    def draw_value(self, fig):
        ax = fig.add_subplot(111)
        rows = []
        for p in self.store.sorted_products(active_only=True):
            v = self.store.stock_of(p["kode"]) * p["harga"]
            if v > 0:
                rows.append((p["nama"], v))
        if not rows:
            note_axes(ax, "Belum ada nilai persediaan")
            return
        rows.sort(key=lambda r: r[1], reverse=True)
        head, rest = rows[:6], rows[6:]
        if rest:
            head.append(("Lainnya", sum(v for _, v in rest)))
        wedges, _t, autos = ax.pie([v for _, v in head], colors=CHART_COLORS[:len(head)], startangle=90,
                                   counterclock=False, autopct=lambda p: f"{p:.0f}%" if p >= 6 else "",
                                   pctdistance=0.78,
                                   wedgeprops=dict(width=0.42, edgecolor="white", linewidth=2))
        for a in autos:
            a.set_color("white")
            a.set_fontsize(8)
            a.set_fontweight("bold")
        ax.legend(wedges, [trunc(n, 24) for n, _ in head], loc="center left", bbox_to_anchor=(1.0, 0.5),
                  fontsize=8, frameon=False)
        ax.set_aspect("equal")

    def draw_alerts(self):
        for w in self.alert_box.winfo_children():
            w.destroy()
        st = self.store
        entries = []  # (produk, stok, batas, label batas, status)
        seen = set()
        for p in st.low_stock():
            seen.add(p["kode"])
            entries.append((p, st.stock_of(p["kode"]), p["stok_min"], "min",
                            stock_status(st.stock_of(p["kode"]), p["stok_min"])))
        for r in st.reorder_table():
            if r["status"] == "Perlu pesan" and r["kode"] not in seen:
                entries.append((st.products[r["kode"]], r["stok"], r["rop"], "ROP", "Waspada"))
        entries = entries[:8]
        if not entries:
            empty_state(self.alert_box, "✅", "Semua stok aman",
                        "Tidak ada barang di bawah minimum maupun titik pesan ulang (ROP).",
                        bg=T.CARD).pack(pady=px(18))
            return
        self.alert_box.columnconfigure(1, weight=1)
        for r, (p, stok, batas, label, status) in enumerate(entries):
            fg, _bg = STATUS_STYLE[status]
            tk.Label(self.alert_box, text=trunc(p["nama"], 30), font=F(9, "bold"), fg=T.TEXT, bg=T.CARD,
                     anchor="w", width=28).grid(row=r, column=0, sticky="w", pady=px(5))
            bar = progress_bar(self.alert_box, stok / float(max(batas * 2, 1)), fg)
            bar.grid(row=r, column=1, sticky="ew", padx=px(8))
            tk.Label(self.alert_box, text=f"{num(stok)} / {label} {num(batas)}", font=F(9, "bold"), fg=fg,
                     bg=T.CARD, width=16, anchor="e").grid(row=r, column=2, sticky="e")
            flat_button(self.alert_box, "＋ Masuk", lambda pr=p: self.quick_in(pr), bg=T.SUCCESS_SOFT,
                        fg=T.SUCCESS, font=F(8, "bold"), padx=px(8), pady=px(2)).grid(row=r, column=3, padx=(px(8), 0))

    def quick_in(self, product):
        QuickTrxDialog(self, self.app, product, "Masuk", self.after_change)

    def after_change(self):
        self.refresh()
        self.app.update_alerts()

    def open_trx(self):
        sel = self.tree.selection()
        t = self.store.find_transaction(sel[0]) if sel else None
        if t:
            TrxDetailDialog(self, self.app, t, self.after_change)

    # ---------- penyegaran ----------
    def refresh(self):
        st = self.store
        today = ref_today()
        self.date_lbl.configure(text=tgl_panjang(dt.date.today()))
        active = [p for p in st.products.values() if p.get("aktif", True)]
        total_stok = sum(st.stock_of(p["kode"]) for p in active)
        cats = {p["kategori"] for p in active}
        self.kpis[0].set(str(len(active)), f"{len(cats)} kategori")
        self.kpis[1].set(num(total_stok), "unit tersedia di gudang")
        self.kpis[2].set(rp(st.inventory_value()), f"Nilai HPP {rp(st.inventory_value(use_hpp=True))}")
        counts = st.status_counts()
        low = counts["Habis"] + counts["Menipis"]
        self.kpis[3].set(str(low), f"{counts['Habis']} habis  •  {counts['Waspada']} waspada",
                         T.DANGER if low else T.SUCCESS)

        # Total seluruh transaksi aktif (semua tanggal) dari database aplikasi.
        now = st.summarize(st.trx_in_range())
        self.kpis[4].set(f"{num(now['masuk_qty'])} unit",
                         f"{now['masuk_trx']} transaksi  •  {rp(now['masuk_nilai'])}", T.SUCCESS)
        self.kpis[5].set(f"{num(now['keluar_qty'])} unit",
                         f"{now['keluar_trx']} transaksi  •  {rp(now['keluar_nilai'])}", T.MUTED)
        self.kpis[6].set(str(now["count"]), f"Net stok {now['net_qty']:+d} unit sejak awal observasi")
        n = st.observation_day(today)
        self.kpis[7].set(f"Hari ke-{max(n, 0)}", f"Mulai {tgl_pendek(st.observation_start())}")

        self.ch_trend.render(self.draw_trend)
        self.ch_status.render(self.draw_status)
        self.ch_level.render(self.draw_level)
        self.ch_top.render(self.draw_top)
        self.ch_value.render(self.draw_value)
        self.draw_alerts()
        self.tree.delete(*self.tree.get_children())
        recent = sorted(st.trx_in_range(status="Aktif"), key=trx_key, reverse=True)[:10]
        for t in recent:
            self.tree.insert("", "end", iid=t["id"], tags=("masuk" if t["jenis"] == "Masuk" else "keluar",),
                             values=(t["id"], t["tanggal"], st.observation_day(t["tanggal"]), t["nama"],
                                     t["jenis"], num(t["jumlah"]), t["alasan"], t.get("user", "")))
        zebra(self.tree)

    def on_show(self):
        self.refresh()
        self.scroll.scroll_top()


# ==============================================================================
#  HALAMAN TRANSAKSI (MASUK / KELUAR)
# ==============================================================================
class TransaksiPage(tk.Frame):
    title = "Transaksi"
    subtitle = "Catat barang masuk dan keluar, bisa banyak barang sekaligus"

    def __init__(self, master, app):
        super().__init__(master, bg=T.BG)
        self.app, self.store = app, app.store
        self.jenis_var = tk.StringVar(value="Keluar")
        self.alasan_var = tk.StringVar()
        self.supplier_var = tk.StringVar()
        self.catatan_var = tk.StringVar()
        self.search_var = tk.StringVar()
        self.cat_var = tk.StringVar(value="Semua kategori")
        self.qty_var = tk.StringVar(value="1")
        self.code_var = tk.StringVar()
        self.batch = []
        self.session = []
        self.columnconfigure(0, weight=3, uniform="trx")
        self.columnconfigure(1, weight=2, uniform="trx")
        self.rowconfigure(0, weight=1)
        self.build_left()
        self.build_right()
        self.search_var.trace_add("write", lambda *a: self.fill_products())
        self.cat_var.trace_add("write", lambda *a: self.fill_products())
        self.jenis_var.trace_add("write", lambda *a: self.on_jenis())

    # ---------- panel kiri: daftar barang ----------
    def build_left(self):
        left = card_frame(self)
        left.grid(row=0, column=0, sticky="nsew", padx=(px(22), px(8)), pady=px(18))
        pad = px(16)
        head = tk.Frame(left, bg=T.CARD)
        head.pack(fill="x", padx=pad, pady=(pad, px(8)))
        section_title(head, "Pilih barang", size=13).pack(side="left")
        muted_label(head, "Klik dua kali untuk menambah").pack(side="right")

        scan = tk.Frame(left, bg=T.PRIMARY_SOFT)
        scan.pack(fill="x", padx=pad)
        tk.Label(scan, text="⌨  Kode barang", font=F(9, "bold"), fg=T.PRIMARY, bg=T.PRIMARY_SOFT).pack(
            side="left", padx=(px(10), px(6)), pady=px(8))
        self.code_entry = styled_entry(scan, self.code_var, width=14)
        self.code_entry.pack(side="left", ipady=px(4))
        self.code_entry.bind("<Return>", lambda e: self.add_by_code())
        muted_label(scan, "ketik kode lalu Enter (mis. PJ001)", bg=T.PRIMARY_SOFT, size=8).pack(
            side="left", padx=px(8))

        filt = tk.Frame(left, bg=T.CARD)
        filt.pack(fill="x", padx=pad, pady=(px(10), px(6)))
        tk.Label(filt, text="🔍", font=FE(11), bg=T.CARD).pack(side="left")
        self.search_entry = styled_entry(filt, self.search_var, width=22)
        self.search_entry.pack(side="left", ipady=px(5), padx=(px(6), px(10)))
        self.cat_combo = styled_combo(filt, ["Semua kategori"], self.cat_var, 16)
        self.cat_combo.pack(side="left", ipady=px(2))

        wrap, self.ptree = make_tree(left, [
            ("kode", "Kode", 70, "center"), ("nama", "Barang", 230, "w"), ("stok", "Stok", 70, "e"),
            ("min", "Min", 55, "e"), ("sat", "Satuan", 70, "center"), ("status", "Status", 80, "center")],
            height=14)
        wrap.pack(fill="both", expand=True, padx=pad, pady=(0, px(8)))
        self.ptree.bind("<Double-1>", lambda e: self.add_selected())
        self.ptree.bind("<Return>", lambda e: self.add_selected())

        add = tk.Frame(left, bg=T.CARD)
        add.pack(fill="x", padx=pad, pady=(0, pad))
        tk.Label(add, text="Jumlah", font=F(10, "bold"), bg=T.CARD, fg=T.TEXT).pack(side="left")
        flat_button(add, "−", lambda: self.step_qty(-1), bg=T.PRIMARY_SOFT, font=F(12, "bold"),
                    padx=px(10), pady=px(2)).pack(side="left", padx=(px(8), 0))
        self.qty_entry = styled_entry(add, self.qty_var, width=6, justify="center", font=F(11, "bold"))
        self.qty_entry.pack(side="left", ipady=px(4), padx=px(4))
        flat_button(add, "+", lambda: self.step_qty(1), bg=T.PRIMARY_SOFT, font=F(12, "bold"),
                    padx=px(10), pady=px(2)).pack(side="left")
        for n in (5, 10, 25):
            flat_button(add, f"{n}", lambda v=n: self.qty_var.set(str(v)), bg=T.BG, fg=T.MUTED, font=F(9, "bold"),
                        padx=px(8), pady=px(3)).pack(side="left", padx=(px(6), 0))
        RoundButton(add, "Tambah ke daftar  ▶", self.add_selected, padx=16, pady=8).pack(side="right")

    # ---------- panel kanan: daftar transaksi ----------
    def build_right(self):
        right = card_frame(self)
        right.grid(row=0, column=1, sticky="nsew", padx=(px(8), px(22)), pady=px(18))
        pad = px(16)
        head = tk.Frame(right, bg=T.CARD)
        head.pack(fill="x", padx=pad, pady=(pad, px(6)))
        titles = tk.Frame(head, bg=T.CARD)
        titles.pack(side="left")
        section_title(titles, "Daftar transaksi", size=13).pack(anchor="w")
        self.no_lbl = muted_label(titles, "")
        self.no_lbl.pack(anchor="w")
        flat_button(head, "Kosongkan", self.confirm_clear, bg=T.DANGER_SOFT, fg=T.DANGER, font=F(9, "bold"),
                    padx=px(10), pady=px(4)).pack(side="right")

        bottom = tk.Frame(right, bg=T.CARD)
        bottom.pack(fill="x", side="bottom", padx=pad, pady=(px(6), pad))
        self.build_bottom(bottom)

        form = tk.Frame(right, bg=T.CARD)
        form.pack(fill="x", padx=pad, side="top")
        form.columnconfigure(1, weight=1)
        self.seg = Segmented(form, JENIS_TRX, self.jenis_var, fill=True, padx=10, pady=8,
                             font=F(11, "bold"))
        self.seg.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, px(8)))
        tk.Label(form, text="Tanggal", font=F(9, "bold"), bg=T.CARD, fg=T.TEXT).grid(row=1, column=0, sticky="w")
        self.date = DateField(form, self.store, bg=T.CARD, width=11)
        self.date.grid(row=1, column=1, sticky="w", pady=px(3))
        tk.Label(form, text="Keterangan", font=F(9, "bold"), bg=T.CARD, fg=T.TEXT).grid(row=2, column=0, sticky="w")
        self.alasan_combo = styled_combo(form, ALASAN_KELUAR, self.alasan_var, 22)
        self.alasan_combo.grid(row=2, column=1, sticky="ew", pady=px(3), ipady=px(2))
        self.supplier_lbl = tk.Label(form, text="Sumber", font=F(9, "bold"), bg=T.CARD, fg=T.TEXT)
        self.supplier_lbl.grid(row=3, column=0, sticky="w")
        self.supplier_combo = ttk.Combobox(form, textvariable=self.supplier_var, font=F(10),
                                           values=[""] + self.store.supplier_names(), width=22)
        self.supplier_combo.grid(row=3, column=1, sticky="ew", pady=px(3), ipady=px(2))
        tk.Label(form, text="Catatan", font=F(9, "bold"), bg=T.CARD, fg=T.TEXT).grid(row=4, column=0, sticky="w")
        styled_entry(form, self.catatan_var, width=22).grid(row=4, column=1, sticky="ew", pady=px(3), ipady=px(4))

        tk.Frame(right, bg=T.BORDER, height=1).pack(fill="x", padx=pad, pady=(px(8), 0), side="top")
        wrap, self.btree = make_tree(right, [
            ("kode", "Kode", 60, "center"), ("nama", "Barang", 150, "w"), ("qty", "Jumlah", 60, "e"),
            ("stok", "Stok kini", 65, "e"), ("sisa", "Stok akhir", 70, "e"), ("nilai", "Nilai", 90, "e")],
            height=7, select="browse")
        wrap.pack(fill="both", expand=True, padx=pad, pady=px(6), side="top")
        self.btree.bind("<Delete>", lambda e: self.remove_selected())
        self.empty = empty_state(wrap, "📋", "Daftar masih kosong", "Pilih barang di sebelah kiri.", bg=T.CARD)

    def build_bottom(self, b):
        ctl = tk.Frame(b, bg=T.CARD)
        ctl.pack(fill="x")
        flat_button(ctl, "−1", lambda: self.change_selected(-1), bg=T.PRIMARY_SOFT, font=F(9, "bold"),
                    padx=px(10), pady=px(3)).pack(side="left")
        flat_button(ctl, "+1", lambda: self.change_selected(1), bg=T.PRIMARY_SOFT, font=F(9, "bold"),
                    padx=px(10), pady=px(3)).pack(side="left", padx=px(4))
        flat_button(ctl, "+10", lambda: self.change_selected(10), bg=T.PRIMARY_SOFT, font=F(9, "bold"),
                    padx=px(10), pady=px(3)).pack(side="left")
        flat_button(ctl, "Hapus baris", self.remove_selected, bg=T.DANGER_SOFT, fg=T.DANGER, font=F(9, "bold"),
                    padx=px(10), pady=px(3)).pack(side="right")
        self.sum_lbl = tk.Label(b, text="", font=F(9), fg=T.MUTED, bg=T.CARD, anchor="w")
        self.sum_lbl.pack(fill="x", pady=(px(8), 0))
        total = tk.Frame(b, bg=T.PRIMARY_SOFT)
        total.pack(fill="x", pady=(px(4), px(8)))
        tk.Label(total, text="Nilai transaksi", font=F(10, "bold"), fg=T.TEXT, bg=T.PRIMARY_SOFT).pack(
            side="left", padx=px(12), pady=px(8))
        self.total_lbl = tk.Label(total, text="Rp 0", font=F(15, "bold"), fg=T.PRIMARY, bg=T.PRIMARY_SOFT)
        self.total_lbl.pack(side="right", padx=px(12))
        self.save_btn = RoundButton(b, "Simpan transaksi  F9", self.save_batch, bg=T.SUCCESS, font=F(12, "bold"),
                                    pady=11)
        self.save_btn.pack(fill="x")
        self.recent_lbl = tk.Label(b, text="", font=F(8), fg=T.MUTED, bg=T.CARD, anchor="w", justify="left",
                                   wraplength=px(380))
        self.recent_lbl.pack(fill="x", pady=(px(6), 0))

    # ---------- daftar barang ----------
    def fill_products(self):
        cats = ["Semua kategori"] + self.store.categories()
        self.cat_combo.configure(values=cats)
        if self.cat_var.get() not in cats:
            self.cat_var.set("Semua kategori")
        q, cat = self.search_var.get().strip().lower(), self.cat_var.get()
        keep = self.ptree.selection()
        self.ptree.delete(*self.ptree.get_children())
        for p in self.store.sorted_products(active_only=True):
            if cat != "Semua kategori" and p["kategori"] != cat:
                continue
            if q and q not in p["nama"].lower() and q not in p["kode"].lower():
                continue
            stok = self.store.stock_of(p["kode"])
            status = stock_status(stok, p["stok_min"])
            tag = {"Habis": "habis", "Menipis": "tipis", "Waspada": "waspada"}.get(status)
            self.ptree.insert("", "end", iid=p["kode"], tags=(tag,) if tag else (),
                              values=(p["kode"], p["nama"], num(stok), num(p["stok_min"]), p["satuan"], status))
        zebra(self.ptree)
        for iid in keep:
            if self.ptree.exists(iid):
                self.ptree.selection_set(iid)

    def step_qty(self, delta):
        self.qty_var.set(str(max(1, parse_int(self.qty_var.get()) + delta)))

    def add_selected(self):
        sel = self.ptree.selection()
        if not sel:
            Toast.show(self, "Pilih barang terlebih dahulu", "warn")
            return
        self.add_item(sel[0], max(1, parse_int(self.qty_var.get())))

    def add_by_code(self):
        kode = self.code_var.get().strip().upper()
        if not kode:
            return
        p = self.store.products.get(kode)
        if not p or not p.get("aktif", True):
            Toast.show(self, f"Kode {kode} tidak ditemukan", "error")
            return
        self.add_item(kode, max(1, parse_int(self.qty_var.get())))
        self.code_var.set("")
        self.code_entry.focus_set()

    def add_item(self, kode, qty):
        stok = self.store.stock_of(kode)
        have = sum(b["jumlah"] for b in self.batch if b["kode"] == kode)
        if self.jenis_var.get() == "Keluar" and have + qty > stok:
            Toast.show(self, f"Stok {self.store.products[kode]['nama']} hanya {num(stok)}", "warn")
            qty = max(0, stok - have)
            if qty <= 0:
                return
        for b in self.batch:
            if b["kode"] == kode:
                b["jumlah"] += qty
                break
        else:
            self.batch.append({"kode": kode, "jumlah": qty})
        self.refresh_batch(select=kode)

    # ---------- daftar transaksi ----------
    def refresh_batch(self, select=None):
        self.btree.delete(*self.btree.get_children())
        sign = 1 if self.jenis_var.get() == "Masuk" else -1
        total_unit, total_val = 0, 0
        for b in self.batch:
            p = self.store.products[b["kode"]]
            stok = self.store.stock_of(b["kode"])
            sisa = stok + sign * b["jumlah"]
            total_unit += b["jumlah"]
            total_val += b["jumlah"] * p["harga"]
            self.btree.insert("", "end", iid=b["kode"], tags=("habis",) if sisa < 0 else (),
                              values=(b["kode"], p["nama"], num(b["jumlah"]), num(stok), num(sisa),
                                      rp(b["jumlah"] * p["harga"])))
        zebra(self.btree)
        if select and self.btree.exists(select):
            self.btree.selection_set(select)
            self.btree.see(select)
        if self.batch:
            self.empty.place_forget()
        else:
            self.empty.place(relx=0.5, rely=0.5, anchor="center")
        self.sum_lbl.configure(text=f"{len(self.batch)} barang  •  {num(total_unit)} unit")
        self.total_lbl.configure(text=rp(total_val))
        self.no_lbl.configure(text=f"Berikutnya {self.store.peek_next_trx_id(self.date.iso() or today_iso())}")

    def change_selected(self, delta):
        sel = self.btree.selection()
        if not sel:
            Toast.show(self, "Pilih baris pada daftar", "warn")
            return
        for b in self.batch:
            if b["kode"] == sel[0]:
                new = b["jumlah"] + delta
                if new <= 0:
                    self.batch.remove(b)
                else:
                    if delta > 0 and self.jenis_var.get() == "Keluar" and new > self.store.stock_of(b["kode"]):
                        Toast.show(self, "Melebihi stok tersedia", "warn")
                        return
                    b["jumlah"] = new
                break
        self.refresh_batch(select=sel[0])

    def remove_selected(self):
        sel = self.btree.selection()
        if not sel:
            return
        self.batch = [b for b in self.batch if b["kode"] != sel[0]]
        self.refresh_batch()

    def confirm_clear(self):
        if not self.batch:
            return
        if messagebox.askyesno("Kosongkan daftar", "Hapus semua barang dari daftar transaksi?", parent=self):
            self.reset_form()

    def reset_form(self):
        self.batch = []
        self.catatan_var.set("")
        self.qty_var.set("1")
        self.refresh_batch()
        self.fill_products()

    def on_jenis(self):
        masuk = self.jenis_var.get() == "Masuk"
        values = ALASAN_MASUK if masuk else ALASAN_KELUAR
        self.alasan_combo.configure(values=values)
        self.alasan_var.set(values[0])
        self.supplier_combo.configure(state="normal" if masuk else "disabled")
        self.supplier_lbl.configure(fg=T.TEXT if masuk else T.SUBTLE)
        if not masuk:
            self.supplier_var.set("")
        else:
            self.supplier_combo.configure(values=[""] + self.store.supplier_names())
        if hasattr(self, "btree"):
            if not masuk:
                for b in self.batch:
                    b["jumlah"] = min(b["jumlah"], max(1, self.store.stock_of(b["kode"])))
            self.refresh_batch()

    # ---------- simpan ----------
    def save_batch(self):
        if not self.batch:
            Toast.show(self, "Daftar transaksi masih kosong", "warn")
            return
        if not self.date.valid():
            Toast.show(self, "Tanggal tidak valid atau berada di masa depan", "error")
            self.date.focus_entry()
            return
        jenis = self.jenis_var.get()
        total_unit = sum(b["jumlah"] for b in self.batch)
        try:
            created = self.store.add_transactions(
                self.batch, self.date.iso(), jenis, self.alasan_var.get(),
                catatan=self.catatan_var.get().strip(), supplier=self.supplier_var.get().strip(),
                user=self.app.user)
        except ValueError as exc:
            Toast.show(self, str(exc), "error", ms=5000)
            return
        stamp = dt.datetime.now().strftime("%H:%M")
        self.session.insert(0, f"{stamp}  {jenis} {num(total_unit)} unit ({len(created)} barang) "
                               f"- {created[0]['id']}")
        self.session = self.session[:4]
        self.recent_lbl.configure(text="Sesi ini:\n" + "\n".join(self.session))
        self.reset_form()
        self.app.update_alerts()
        Toast.show(self, f"{len(created)} baris transaksi {jenis.lower()} tersimpan", "success")

    # ---------- siklus halaman ----------
    def focus_search(self):
        self.search_entry.focus_set()
        self.search_entry.select_range(0, "end")

    def new_item(self):
        self.code_entry.focus_set()

    def on_show(self):
        self.supplier_combo.configure(values=[""] + self.store.supplier_names())
        self.on_jenis()
        self.fill_products()
        self.refresh_batch()
        self.code_entry.focus_set()


# ==============================================================================
#  HALAMAN RIWAYAT TRANSAKSI
# ==============================================================================
class RiwayatPage(tk.Frame):
    title = "Riwayat transaksi"
    subtitle = "Cari, tinjau, ubah, batalkan, dan ekspor transaksi"

    def __init__(self, master, app):
        super().__init__(master, bg=T.BG)
        self.app, self.store = app, app.store
        self.period_var = tk.StringVar(value="7 Hari")
        self.jenis_var = tk.StringVar(value="Semua jenis")
        self.alasan_var = tk.StringVar(value="Semua keterangan")
        self.status_var = tk.StringVar(value="Aktif")
        self.search_var = tk.StringVar()
        self._busy = False
        pad = px(22)

        bar, row = toolbar(self)
        bar.pack(fill="x", padx=pad, pady=(px(18), px(8)))
        tk.Label(row, text="🔍", font=FE(11), bg=T.CARD).pack(side="left")
        self.search_entry = styled_entry(row, self.search_var, width=24)
        self.search_entry.pack(side="left", ipady=px(5), padx=(px(6), px(14)))
        Segmented(row, ["Hari Ini", "7 Hari", "30 Hari", "Observasi", "Semua"], self.period_var,
                  command=self.apply_preset, padx=10, pady=4).pack(side="left")
        RoundButton(row, "Ekspor CSV", self.export, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=14, pady=7).pack(side="right")
        RoundButton(row, "Format formulir", self.export_form, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=14,
                    pady=7).pack(side="right", padx=px(8))
        RoundButton(row, "Impor CSV", self.import_csv, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=14, pady=7).pack(side="right")

        row2 = tk.Frame(bar, bg=T.CARD)
        row2.pack(fill="x", padx=px(16), pady=(0, px(12)))
        tk.Label(row2, text="Dari", font=F(9), fg=T.MUTED, bg=T.CARD).pack(side="left")
        self.from_field = DateField(row2, self.store, value=dt.date.today(), bg=T.CARD, width=11,
                                    on_change=self.on_dates, show_hint=False, allow_future=True)
        self.from_field.pack(side="left", padx=(px(6), px(10)))
        tk.Label(row2, text="sampai", font=F(9), fg=T.MUTED, bg=T.CARD).pack(side="left")
        self.to_field = DateField(row2, self.store, value=dt.date.today(), bg=T.CARD, width=11,
                                  on_change=self.on_dates, show_hint=False, allow_future=True)
        self.to_field.pack(side="left", padx=(px(6), px(14)))
        styled_combo(row2, ["Semua jenis"] + JENIS_TRX, self.jenis_var, 12).pack(side="left", ipady=px(2))
        styled_combo(row2, ["Semua keterangan"] + sorted(set(ALASAN_MASUK + ALASAN_KELUAR)), self.alasan_var,
                     20).pack(side="left", padx=px(6), ipady=px(2))
        styled_combo(row2, ["Aktif", "Dibatalkan", "Semua status"], self.status_var, 13).pack(side="left", ipady=px(2))
        for var in (self.search_var, self.jenis_var, self.alasan_var, self.status_var):
            var.trace_add("write", lambda *a: self.refresh())

        table = card_frame(self)
        table.pack(fill="both", expand=True, padx=pad, pady=(0, px(10)))
        wrap, self.tree = make_tree(table, [
            ("id", "No. transaksi", 130, "w"), ("tgl", "Tanggal", 90, "center"), ("hari", "Hari ke-", 60, "center"),
            ("kode", "Kode", 60, "center"), ("nama", "Barang", 200, "w"), ("jenis", "Jenis", 70, "center"),
            ("qty", "Jumlah", 70, "e"), ("nilai", "Nilai", 100, "e"), ("alasan", "Keterangan", 130, "w"),
            ("pemasok", "Sumber", 130, "w"), ("user", "Petugas", 80, "center"), ("status", "Status", 80, "center")],
            height=14)
        wrap.pack(fill="both", expand=True, padx=px(8), pady=px(8))
        self.tree.bind("<Double-1>", lambda e: self.open_selected())
        self.menu = tk.Menu(self, tearoff=0)
        self.menu.add_command(label="Lihat rincian", command=self.open_selected)
        self.menu.add_command(label="Ubah transaksi", command=self.edit_selected)
        self.menu.add_command(label="Batalkan transaksi", command=self.void_selected)
        for seq in ("<Button-3>", "<Button-2>"):
            self.tree.bind(seq, self.popup)
        self.empty = empty_state(table, "🧾", "Tidak ada transaksi", "Ubah filter atau catat transaksi baru.", bg=T.CARD)

        foot = tk.Frame(self, bg=T.BG)
        foot.pack(fill="x", padx=pad, pady=(0, px(16)))
        self.summary = tk.Label(foot, text="", font=F(10, "bold"), fg=T.TEXT, bg=T.BG)
        self.summary.pack(side="left")
        muted_label(foot, "Klik judul kolom untuk mengurutkan  •  Klik dua kali atau klik kanan untuk aksi",
                    bg=T.BG).pack(side="right")

    def apply_preset(self):
        today = ref_today()
        p = self.period_var.get()
        self._busy = True
        if p == "Hari Ini":
            start, end = today, today
        elif p == "7 Hari":
            start, end = today - dt.timedelta(days=6), today
        elif p == "30 Hari":
            start, end = today - dt.timedelta(days=29), today
        elif p == "Observasi":
            start, end = self.store.observation_start(), today
        else:
            start, end = None, None
        self.from_field.set_date(start)
        self.to_field.set_date(end)
        self._busy = False
        self.refresh()

    def on_dates(self):
        if not self._busy and hasattr(self, "tree"):
            self.refresh()

    def filtered(self):
        start, end = self.from_field.get_date(), self.to_field.get_date()
        status = self.status_var.get()
        trxs = self.store.trx_in_range(start, end, status=None if status == "Semua status" else status)
        jenis, alasan = self.jenis_var.get(), self.alasan_var.get()
        q = self.search_var.get().strip().lower()
        out = []
        for t in trxs:
            if jenis != "Semua jenis" and t["jenis"] != jenis:
                continue
            if alasan != "Semua keterangan" and t["alasan"] != alasan:
                continue
            if q and q not in t["id"].lower() and q not in t["nama"].lower() and q not in t["kode"].lower() \
                    and q not in t.get("catatan", "").lower() and q not in t.get("supplier", "").lower():
                continue
            out.append(t)
        return sorted(out, key=trx_key, reverse=True)

    def refresh(self):
        trxs = self.filtered()
        self.tree.delete(*self.tree.get_children())
        for t in trxs:
            tag = "batal" if t["status"] != "Aktif" else ("masuk" if t["jenis"] == "Masuk" else "keluar")
            self.tree.insert("", "end", iid=t["id"], tags=(tag,), values=(
                t["id"], t["tanggal"], self.store.observation_day(t["tanggal"]), t["kode"], t["nama"], t["jenis"],
                num(t["jumlah"]), rp(t["jumlah"] * t["harga"]), t["alasan"], t.get("supplier", ""),
                t.get("user", ""), t["status"]))
        zebra(self.tree)
        act = [t for t in trxs if t["status"] == "Aktif"]
        s = self.store.summarize(act)
        self.summary.configure(
            text=f"{len(trxs)} transaksi  •  Masuk {num(s['masuk_qty'])} unit ({rp(s['masuk_nilai'])})  •  "
                 f"Keluar {num(s['keluar_qty'])} unit ({rp(s['keluar_nilai'])})")
        if trxs:
            self.empty.place_forget()
        else:
            self.empty.place(relx=0.5, rely=0.5, anchor="center")

    def selected(self):
        sel = self.tree.selection()
        return self.store.find_transaction(sel[0]) if sel else None

    def popup(self, event):
        iid = self.tree.identify_row(event.y)
        if iid:
            self.tree.selection_set(iid)
            t = self.selected()
            active = bool(t and t["status"] == "Aktif")
            self.menu.entryconfigure(1, state="normal" if active and self.app.can("ubah_trx") else "disabled")
            self.menu.entryconfigure(2, state="normal" if active and self.app.can("batal_trx") else "disabled")
            self.menu.tk_popup(event.x_root, event.y_root)

    def open_selected(self):
        t = self.selected()
        if not t:
            Toast.show(self, "Pilih transaksi dulu", "warn")
            return
        TrxDetailDialog(self, self.app, t, self.after_change)

    def edit_selected(self):
        t = self.selected()
        if t and self.app.can("ubah_trx"):
            TrxEditDialog(self, self.app, t, self.after_change)

    def void_selected(self):
        t = self.selected()
        if not t or not self.app.can("batal_trx"):
            return

        def do(reason):
            ok, msg = self.store.void_transaction(t["id"], self.app.user, reason)
            Toast.show(self, msg, "success" if ok else "error", ms=4500)
            if ok:
                self.after_change()

        PromptDialog(self, "Batalkan transaksi", f"Batalkan {t['id']} ({t['jenis']} {num(t['jumlah'])} {t['nama']})?",
                     do, ok_text="Batalkan transaksi", danger=True, input_label="Alasan pembatalan (opsional)",
                     height=320)

    def after_change(self):
        self.refresh()
        self.app.update_alerts()

    def export(self):
        trxs = self.filtered()
        if not trxs:
            Toast.show(self, "Tidak ada data untuk diekspor", "warn")
            return
        rows = [[t["id"], t["tanggal"], self.store.observation_day(t["tanggal"]), t["kode"], t["nama"], t["jenis"],
                 t["jumlah"], t["harga"], t["jumlah"] * t["harga"], t["alasan"], t.get("supplier", ""),
                 t.get("catatan", ""), t.get("user", ""), t["status"]] for t in reversed(trxs)]
        path = export_csv(self, "riwayat_transaksi.csv",
                          ["No. Transaksi", "Tanggal", "Hari ke-", "Kode", "Barang", "Jenis", "Jumlah",
                           "Harga per Unit", "Nilai", "Keterangan", "Sumber", "Catatan", "Petugas", "Status"], rows)
        if path:
            Toast.show(self, f"{len(rows)} transaksi diekspor", "success")

    def export_form(self):
        rows = self.store.export_observasi_rows(self.from_field.get_date(), self.to_field.get_date())
        if not rows:
            Toast.show(self, "Tidak ada data untuk diekspor", "warn")
            return
        path = export_csv(self, "formulir_observasi_inventory.csv", Store.OBSERVASI_HEADERS, rows)
        if path:
            Toast.show(self, "Diekspor sesuai format formulir observasi", "success")

    def import_csv(self):
        ImportDialog(self, self.app, self.after_change)

    def focus_search(self):
        self.search_entry.focus_set()
        self.search_entry.select_range(0, "end")

    def on_show(self):
        self.apply_preset()


# ==============================================================================
#  HALAMAN DATA BARANG
# ==============================================================================
class BarangPage(tk.Frame):
    title = "Data barang"
    subtitle = "Master data persediaan: stok awal, masuk, keluar, dan saldo akhir"

    STATUS_FILTERS = ["Aktif saja", "Semua", "Habis", "Menipis", "Waspada", "Aman", "Nonaktif"]

    def __init__(self, master, app):
        super().__init__(master, bg=T.BG)
        self.app, self.store = app, app.store
        self.search_var = tk.StringVar()
        self.cat_var = tk.StringVar(value="Semua kategori")
        self.status_var = tk.StringVar(value="Aktif saja")
        pad = px(22)

        specs = [("🛒", "Jumlah barang", T.PRIMARY, T.PRIMARY_SOFT), ("📦", "Total stok akhir", T.INFO, T.INFO_SOFT),
                 ("💰", "Nilai persediaan", T.SUCCESS, T.SUCCESS_SOFT), ("⚠️", "Perlu perhatian", T.WARN, T.WARN_SOFT)]
        grid, self.kpis = kpi_grid(self, specs)
        grid.pack(fill="x", padx=pad, pady=(px(14), px(4)))

        bar, row = toolbar(self)
        bar.pack(fill="x", padx=pad, pady=px(8))
        tk.Label(row, text="🔍", font=FE(11), bg=T.CARD).pack(side="left")
        self.search_entry = styled_entry(row, self.search_var, width=22)
        self.search_entry.pack(side="left", ipady=px(5), padx=(px(6), px(10)))
        self.cat_combo = styled_combo(row, ["Semua kategori"], self.cat_var, 16)
        self.cat_combo.pack(side="left", ipady=px(2))
        styled_combo(row, self.STATUS_FILTERS, self.status_var, 12).pack(side="left", padx=px(8), ipady=px(2))
        RoundButton(row, "＋ Tambah barang", self.add, bg=T.SUCCESS, padx=14, pady=7).pack(side="right")
        RoundButton(row, "Ekspor", self.export, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=14, pady=7).pack(side="right", padx=px(8))
        RoundButton(row, "Ubah", self.edit, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=14, pady=7).pack(side="right")

        row2 = tk.Frame(bar, bg=T.CARD)
        row2.pack(fill="x", padx=px(16), pady=(0, px(12)))
        RoundButton(row2, "📥 Barang masuk", lambda: self.quick("Masuk"), bg=T.SUCCESS_SOFT, fg=T.SUCCESS,
                    padx=12, pady=6).pack(side="left")
        RoundButton(row2, "📤 Barang keluar", lambda: self.quick("Keluar"), bg=T.PRIMARY_SOFT, fg=T.PRIMARY,
                    padx=12, pady=6).pack(side="left", padx=px(6))
        RoundButton(row2, "📇 Kartu stok", self.open_card, bg=T.INFO_SOFT, fg=T.INFO, padx=12, pady=6).pack(side="left")
        RoundButton(row2, "Hapus", self.delete, bg=T.DANGER_SOFT, fg=T.DANGER, padx=12, pady=6).pack(side="right")
        RoundButton(row2, "Aktif/nonaktif", self.toggle_active, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=12,
                    pady=6).pack(side="right", padx=px(6))
        RoundButton(row2, "Impor CSV", self.import_csv, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=12, pady=6).pack(side="right")
        for var in (self.search_var, self.cat_var, self.status_var):
            var.trace_add("write", lambda *a: self.refresh())

        table = card_frame(self)
        table.pack(fill="both", expand=True, padx=pad, pady=(px(2), px(6)))
        wrap, self.tree = make_tree(table, [
            ("kode", "Kode", 60, "center"), ("nama", "Nama barang/produk", 210, "w"), ("kat", "Kategori", 95, "w"), ("sub", "Sub-kategori", 115, "w"),
            ("sat", "Satuan", 65, "center"), ("awal", "Stok awal", 65, "e"), ("masuk", "Masuk", 60, "e"),
            ("keluar", "Keluar", 60, "e"), ("akhir", "Stok akhir", 70, "e"), ("min", "Minimum", 65, "e"),
            ("harga", "Harga/unit", 85, "e"), ("nilai", "Nilai", 95, "e"), ("lokasi", "Lokasi", 65, "center"),
            ("status", "Status", 75, "center")], height=13)
        wrap.pack(fill="both", expand=True, padx=px(8), pady=px(8))
        self.tree.bind("<Double-1>", lambda e: self.edit())
        self.tree.bind("<<TreeviewSelect>>", lambda e: self.update_info())
        self.tree.bind("<Delete>", lambda e: self.delete())
        self.empty = empty_state(table, "🛒", "Belum ada barang", "Klik “Tambah barang” untuk memulai.", bg=T.CARD)

        info = card_frame(self)
        info.pack(fill="x", padx=pad, pady=(0, px(14)))
        self.info = tk.Label(info, text="Pilih barang untuk melihat ringkasan.", font=F(10), fg=T.MUTED,
                             bg=T.CARD, anchor="w", justify="left")
        self.info.pack(fill="x", padx=px(16), pady=px(10))

    def refresh(self):
        st = self.store
        cats = ["Semua kategori"] + st.categories()
        self.cat_combo.configure(values=cats)
        if self.cat_var.get() not in cats:
            self.cat_var.set("Semua kategori")
        q, cat, flt = self.search_var.get().strip().lower(), self.cat_var.get(), self.status_var.get()
        keep = self.tree.selection()
        self.tree.delete(*self.tree.get_children())
        for p in st.sorted_products():
            kode = p["kode"]
            status = st.status_of(kode)
            if flt == "Aktif saja" and status == "Nonaktif":
                continue
            if flt not in ("Aktif saja", "Semua") and status != flt:
                continue
            if cat != "Semua kategori" and p["kategori"] != cat:
                continue
            if q and q not in p["nama"].lower() and q not in kode.lower() and q not in p.get("lokasi", "").lower() \
                    and q not in p.get("subkategori", "").lower():
                continue
            stok = st.stock_of(kode)
            tag = {"Habis": "habis", "Menipis": "tipis", "Waspada": "waspada", "Nonaktif": "nonaktif"}.get(status)
            self.tree.insert("", "end", iid=kode, tags=(tag,) if tag else (), values=(
                kode, p["nama"], p["kategori"], p.get("subkategori", ""), p["satuan"], num(p["stok_awal"]), num(st.total_in(kode)),
                num(st.total_out(kode)), num(stok), num(p["stok_min"]), rp(p["harga"]), rp(stok * p["harga"]),
                p.get("lokasi", ""), status))
        zebra(self.tree)
        for iid in keep:
            if self.tree.exists(iid):
                self.tree.selection_set(iid)
        if self.tree.get_children():
            self.empty.place_forget()
        else:
            self.empty.place(relx=0.5, rely=0.5, anchor="center")
        active = [p for p in st.products.values() if p.get("aktif", True)]
        counts = st.status_counts()
        self.kpis[0].set(str(len(active)), f"{len(st.products) - len(active)} nonaktif  •  {len(st.categories())} kategori")
        self.kpis[1].set(num(sum(st.stock_of(p["kode"]) for p in active)), "unit pada akhir periode berjalan")
        self.kpis[2].set(rp(st.inventory_value()), f"HPP {rp(st.inventory_value(use_hpp=True))}")
        need = counts["Habis"] + counts["Menipis"]
        self.kpis[3].set(str(need), f"{counts['Habis']} habis  •  {counts['Waspada']} waspada",
                         T.DANGER if need else T.SUCCESS)
        self.update_info()

    def selected(self):
        sel = self.tree.selection()
        return self.store.products.get(sel[0]) if sel else None

    def update_info(self):
        p = self.selected()
        if not p:
            self.info.configure(text="Pilih barang untuk melihat ringkasan.", fg=T.MUTED)
            return
        st = self.store
        avg_map, days = st.window_usage()
        avg = avg_map.get(p["kode"], 0.0)
        stok = st.stock_of(p["kode"])
        margin = safe_div(p["harga"] - p["hpp"], p["harga"]) * 100
        cover = f"cukup ±{dec(stok / avg, 1)} hari" if avg > 0 else "belum ada permintaan"
        text = (f"{p['kode']}  •  {p['nama']}" + (f"  [{p['subkategori']}]" if p.get("subkategori") else "") + (f"  ({p['konversi']})" if p.get("konversi") else "") + f"   |   Rata-rata keluar {dec(avg, 1)} {p['satuan'].lower()}/hari "
                f"({days} hari terakhir), {cover}   |   Margin {margin:.0f}% ({rp(p['harga'] - p['hpp'])}/unit)"
                f"   |   Rumus: {num(p['stok_awal'])} + {num(st.total_in(p['kode']))} - "
                f"{num(st.total_out(p['kode']))} = {num(stok)}")
        self.info.configure(text=text, fg=T.TEXT)

    def after_change(self, msg=None):
        self.refresh()
        self.app.update_alerts()
        if msg:
            Toast.show(self, msg, "success")

    def add(self):
        ProductDialog(self, self.app, None, lambda: self.after_change("Barang ditambahkan"))

    def new_item(self):
        self.add()

    def edit(self):
        p = self.selected()
        if not p:
            Toast.show(self, "Pilih barang dulu", "warn")
            return
        ProductDialog(self, self.app, p, lambda: self.after_change("Data barang diperbarui"))

    def quick(self, jenis):
        p = self.selected()
        if not p:
            Toast.show(self, "Pilih barang dulu", "warn")
            return
        if not p.get("aktif", True):
            Toast.show(self, "Barang nonaktif tidak bisa bertransaksi", "warn")
            return
        QuickTrxDialog(self, self.app, p, jenis, lambda: self.after_change("Transaksi tersimpan"))

    def open_card(self):
        p = self.selected()
        if not p:
            Toast.show(self, "Pilih barang dulu", "warn")
            return
        self.app.open_kartu(p["kode"])

    def toggle_active(self):
        p = self.selected()
        if not p:
            Toast.show(self, "Pilih barang dulu", "warn")
            return
        flag = not p.get("aktif", True)
        self.store.set_product_active(p["kode"], flag, self.app.user)
        self.after_change("Barang diaktifkan" if flag else "Barang dinonaktifkan")

    def delete(self):
        p = self.selected()
        if not p:
            Toast.show(self, "Pilih barang dulu", "warn")
            return
        if not self.app.can("hapus_produk"):
            Toast.show(self, "Hanya Admin yang boleh menghapus barang", "error")
            return
        if self.store.has_history(p["kode"]):
            Toast.show(self, "Barang punya riwayat transaksi; gunakan Aktif/nonaktif", "warn", ms=4500)
            return
        if messagebox.askyesno("Hapus barang", f"Hapus {p['nama']} dari data barang?", parent=self):
            try:
                self.store.delete_product(p["kode"], self.app.user)
            except ValueError as exc:
                Toast.show(self, str(exc), "error")
                return
            self.after_change("Barang dihapus")

    def import_csv(self):
        ImportDialog(self, self.app, self.after_change)

    def export(self):
        rows = []
        for iid in self.tree.get_children():
            v = self.tree.item(iid)["values"]
            p = self.store.products[iid]
            rows.append([p["kode"], p["nama"], p["kategori"], p.get("subkategori", ""), p["satuan"], p["stok_awal"],
                         self.store.total_in(iid), self.store.total_out(iid), self.store.stock_of(iid), p["stok_min"],
                         p["harga"], p["hpp"], self.store.stock_of(iid) * p["harga"], p.get("lokasi", ""), v[-1],
                         p.get("konversi", "")])
        if not rows:
            Toast.show(self, "Tidak ada data untuk diekspor", "warn")
            return
        path = export_csv(self, "data_barang.csv",
                          ["Kode Barang", "Nama Barang/Produk", "Kategori", "Sub-kategori", "Satuan", "Stok Awal",
                           "Total Masuk", "Total Keluar", "Stok Akhir", "Stok Minimum", "Harga per Unit", "HPP",
                           "Nilai Persediaan", "Lokasi", "Status", "Konversi satuan"], rows)
        if path:
            Toast.show(self, f"{len(rows)} barang diekspor", "success")

    def focus_search(self):
        self.search_entry.focus_set()
        self.search_entry.select_range(0, "end")

    def on_show(self):
        self.refresh()


# ==============================================================================
#  HALAMAN PEMASOK
# ==============================================================================
class SupplierPage(tk.Frame):
    title = "Pemasok & sumber barang"
    subtitle = "Pemasok dan distributor yang mengisi stok"

    def __init__(self, master, app):
        super().__init__(master, bg=T.BG)
        self.app, self.store = app, app.store
        self.search_var = tk.StringVar()
        pad = px(22)
        self.columnconfigure(0, weight=3, uniform="sup")
        self.columnconfigure(1, weight=2, uniform="sup")
        self.rowconfigure(1, weight=1)

        bar, row = toolbar(self)
        bar.grid(row=0, column=0, columnspan=2, sticky="ew", padx=pad, pady=(px(18), px(8)))
        tk.Label(row, text="🔍", font=FE(11), bg=T.CARD).pack(side="left")
        self.search_entry = styled_entry(row, self.search_var, width=26)
        self.search_entry.pack(side="left", ipady=px(5), padx=(px(6), 0))
        RoundButton(row, "＋ Tambah pemasok", self.add, bg=T.SUCCESS, padx=14, pady=7).pack(side="right")
        RoundButton(row, "Hapus", self.delete, bg=T.DANGER_SOFT, fg=T.DANGER, padx=14, pady=7).pack(side="right", padx=px(8))
        RoundButton(row, "Aktif/nonaktif", self.toggle, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=14, pady=7).pack(side="right")
        RoundButton(row, "Ubah", self.edit, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=14, pady=7).pack(side="right", padx=px(8))
        self.search_var.trace_add("write", lambda *a: self.refresh())

        table = card_frame(self)
        table.grid(row=1, column=0, sticky="nsew", padx=(pad, px(8)), pady=(0, px(18)))
        wrap, self.tree = make_tree(table, [
            ("id", "ID", 50, "center"), ("nama", "Nama pemasok", 200, "w"), ("telp", "Telepon", 110, "w"),
            ("produk", "Produk disuplai", 160, "w"), ("trx", "Trx masuk", 70, "e"), ("unit", "Unit masuk", 75, "e"),
            ("status", "Status", 70, "center")], height=14)
        wrap.pack(fill="both", expand=True, padx=px(8), pady=px(8))
        self.tree.tag_configure("nonaktif", foreground=T.SUBTLE)
        self.tree.bind("<Double-1>", lambda e: self.edit())

        self.chart = ChartCard(self, "Barang masuk per sumber", "Total unit masuk sejak awal observasi", height=300)
        self.chart.grid(row=1, column=1, sticky="nsew", padx=(px(8), pad), pady=(0, px(18)))

    def refresh(self):
        q = self.search_var.get().strip().lower()
        totals = Store.supplier_totals(self.store.trx_in_range())
        self.tree.delete(*self.tree.get_children())
        for s in self.store.suppliers:
            if q and q not in s["nama"].lower() and q not in s.get("produk", "").lower():
                continue
            t = totals.get(s["nama"], [0, 0, 0])
            self.tree.insert("", "end", iid=s["id"], tags=() if s.get("aktif", True) else ("nonaktif",),
                             values=(s["id"], s["nama"], s.get("telepon", ""), s.get("produk", ""), t[0], num(t[1]),
                                     "Aktif" if s.get("aktif", True) else "Nonaktif"))
        zebra(self.tree)
        self.chart.render(lambda fig: self.draw(fig, totals))

    def draw(self, fig, totals):
        ax = fig.add_subplot(111)
        style_axes(ax)
        items = sorted(totals.items(), key=lambda kv: kv[1][1], reverse=True)[:8][::-1]
        if not items:
            note_axes(ax, "Belum ada barang masuk")
            return
        names = [trunc(k, 28) for k, _ in items]
        vals = [v[1] for _, v in items]
        bars = ax.barh(names, vals, color=CHART_COLORS[:len(vals)][::-1], height=0.6, zorder=2)
        ax.grid(axis="x", color="#E4F0E7", zorder=0)
        ax.tick_params(axis="y", labelsize=8, colors=T.TEXT)
        for rect, val in zip(bars, vals):
            ax.text(val + max(vals) * 0.01, rect.get_y() + rect.get_height() / 2, num(val), va="center",
                    fontsize=8, fontweight="bold", color=T.TEXT)
        ax.set_xlim(0, max(vals) * 1.15)

    def selected(self):
        sel = self.tree.selection()
        return self.store.find_supplier(sel[0]) if sel else None

    def add(self):
        SupplierDialog(self, self.app, None, self.refresh)

    def new_item(self):
        self.add()

    def edit(self):
        s = self.selected()
        if not s:
            Toast.show(self, "Pilih pemasok dulu", "warn")
            return
        SupplierDialog(self, self.app, s, self.refresh)

    def toggle(self):
        s = self.selected()
        if not s:
            Toast.show(self, "Pilih pemasok dulu", "warn")
            return
        self.store.update_supplier(s["id"], {"aktif": not s.get("aktif", True)}, self.app.user)
        self.refresh()

    def delete(self):
        s = self.selected()
        if not s:
            Toast.show(self, "Pilih pemasok dulu", "warn")
            return
        if not self.app.can("hapus_supplier"):
            Toast.show(self, "Hanya Admin yang boleh menghapus pemasok", "error")
            return
        if messagebox.askyesno("Hapus pemasok", f"Hapus {s['nama']}?", parent=self):
            try:
                self.store.delete_supplier(s["id"], self.app.user)
            except ValueError as exc:
                Toast.show(self, str(exc), "error", ms=4500)
                return
            self.refresh()

    def focus_search(self):
        self.search_entry.focus_set()

    def on_show(self):
        self.refresh()


# ==============================================================================
#  HALAMAN KARTU STOK
# ==============================================================================
class KartuStokPage(tk.Frame):
    title = "Kartu stok"
    subtitle = "Riwayat mutasi dan saldo berjalan untuk satu barang"

    def __init__(self, master, app):
        super().__init__(master, bg=T.BG)
        self.app, self.store = app, app.store
        self.choice_var = tk.StringVar()
        self.period_var = tk.StringVar(value="Observasi")
        self.kode = None
        self._busy = False
        pad = px(22)
        self.scroll = ScrollFrame(self, bg=T.BG)
        self.scroll.pack(fill="both", expand=True)
        body = self.scroll.inner
        body.columnconfigure(0, weight=1)

        bar, row = toolbar(body)
        bar.grid(row=0, column=0, sticky="ew", padx=pad, pady=(px(18), px(8)))
        flat_button(row, "◀", lambda: self.step(-1), bg=T.PRIMARY_SOFT, font=F(11, "bold"), padx=px(10)).pack(side="left")
        self.combo = SearchCombo(row, [], textvariable=self.choice_var, width=44)
        self.combo.pack(side="left", padx=px(6), ipady=px(3))
        flat_button(row, "▶", lambda: self.step(1), bg=T.PRIMARY_SOFT, font=F(11, "bold"), padx=px(10)).pack(side="left")
        self.combo.bind("<<ComboboxSelected>>", lambda e: self.load_from_choice())
        self.combo.bind("<Return>", lambda e: self.load_from_choice())
        RoundButton(row, "Ekspor CSV", self.export, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=14, pady=7).pack(side="right")
        RoundButton(row, "Cetak kartu", self.show_text, bg=T.ACCENT, padx=14, pady=7).pack(side="right", padx=px(8))
        row2 = tk.Frame(bar, bg=T.CARD)
        row2.pack(fill="x", padx=px(16), pady=(0, px(12)))
        Segmented(row2, ["7 Hari", "14 Hari", "30 Hari", "Observasi", "Semua"], self.period_var, command=self.apply_preset,
                  padx=10, pady=4).pack(side="left")
        tk.Label(row2, text="Dari", font=F(9), fg=T.MUTED, bg=T.CARD).pack(side="left", padx=(px(16), px(4)))
        self.from_field = DateField(row2, self.store, bg=T.CARD, width=11, on_change=self.on_dates,
                                    show_hint=False, allow_future=True)
        self.from_field.pack(side="left")
        tk.Label(row2, text="sampai", font=F(9), fg=T.MUTED, bg=T.CARD).pack(side="left", padx=px(8))
        self.to_field = DateField(row2, self.store, bg=T.CARD, width=11, on_change=self.on_dates,
                                  show_hint=False, allow_future=True)
        self.to_field.pack(side="left")

        self.head_card = card_frame(body)
        self.head_card.grid(row=1, column=0, sticky="ew", padx=pad, pady=px(8))
        self.head_inner = tk.Frame(self.head_card, bg=T.CARD)
        self.head_inner.pack(fill="x", padx=px(18), pady=px(14))

        grid, self.kpis = kpi_grid(body, [
            ("🏁", "Saldo awal periode", T.INFO, T.INFO_SOFT), ("📥", "Total masuk", T.SUCCESS, T.SUCCESS_SOFT),
            ("📤", "Total keluar", T.PRIMARY, T.PRIMARY_SOFT), ("📦", "Saldo akhir", T.VIOLET, T.VIOLET_SOFT)])
        grid.grid(row=2, column=0, sticky="ew", padx=pad, pady=px(2))

        self.chart = ChartCard(body, "Grafik saldo stok", "Garis: saldo  •  Putus-putus: stok minimum  •  Batang: masuk/keluar",
                               height=260)
        self.chart.grid(row=3, column=0, sticky="ew", padx=pad, pady=px(8))

        table = card_frame(body)
        table.grid(row=4, column=0, sticky="ew", padx=pad, pady=(px(4), px(22)))
        wrap, self.tree = make_tree(table, [
            ("tgl", "Tanggal", 90, "center"), ("hari", "Hari ke-", 60, "center"), ("id", "No. transaksi", 130, "w"),
            ("alasan", "Keterangan", 140, "w"), ("masuk", "Masuk", 70, "e"), ("keluar", "Keluar", 70, "e"),
            ("saldo", "Saldo", 80, "e"), ("user", "Petugas", 80, "center"), ("catatan", "Catatan", 200, "w")],
            height=14)
        wrap.pack(fill="x", padx=px(8), pady=px(8))
        self.tree.bind("<Double-1>", lambda e: self.open_trx())
        self.rows_cache = []

    # ---------- pilihan barang ----------
    def fill_choices(self):
        choices = self.store.product_choices(active_only=False)
        self.combo.set_values(choices)
        if self.kode not in self.store.products:
            self.kode = None
        if not self.kode and choices:
            self.kode = Store.kode_from_choice(choices[0])
        if self.kode:
            self.choice_var.set(self.store.product_label(self.kode))

    def load_from_choice(self):
        kode = Store.kode_from_choice(self.choice_var.get())
        if kode in self.store.products:
            self.kode = kode
            self.refresh()

    def show_product(self, kode):
        if kode in self.store.products:
            self.kode = kode
            self.choice_var.set(self.store.product_label(kode))
            self.refresh()

    def step(self, delta):
        kodes = [p["kode"] for p in self.store.sorted_products()]
        if not kodes or not self.kode:
            return
        idx = (kodes.index(self.kode) + delta) % len(kodes) if self.kode in kodes else 0
        self.show_product(kodes[idx])

    # ---------- periode ----------
    def apply_preset(self):
        today = ref_today()
        p = self.period_var.get()
        self._busy = True
        if p == "Observasi":
            start, end = self.store.observation_start(), today
        elif p == "Semua":
            start, end = None, None
        else:
            start, end = today - dt.timedelta(days=int(p.split()[0]) - 1), today
        self.from_field.set_date(start)
        self.to_field.set_date(end)
        self._busy = False
        self.refresh()

    def on_dates(self):
        if not self._busy and hasattr(self, "tree"):
            self.refresh()

    # ---------- tampilan ----------
    def refresh(self):
        if not self.kode or self.kode not in self.store.products:
            return
        st = self.store
        p = st.products[self.kode]
        start, end = self.from_field.get_date(), self.to_field.get_date()
        opening, rows = st.ledger(self.kode, start, end)
        self.rows_cache = rows
        for w in self.head_inner.winfo_children():
            w.destroy()
        left = tk.Frame(self.head_inner, bg=T.CARD)
        left.pack(side="left", fill="x", expand=True)
        tk.Label(left, text=f"{p['kode']}  •  {p['nama']}", font=F(15, "bold"), fg=T.TEXT, bg=T.CARD,
                 anchor="w").pack(anchor="w")
        info = (f"{p['kategori']}  •  Satuan {p['satuan']}  •  Stok awal {num(p['stok_awal'])}  •  "
                f"Minimum {num(p['stok_min'])}  •  Harga {rp(p['harga'])}  •  Lokasi {p.get('lokasi') or '-'}")
        muted_label(left, info, size=9).pack(anchor="w", pady=(px(2), 0))
        status_badge(self.head_inner, st.status_of(self.kode), size=10).pack(side="right")

        masuk = sum(r["trx"]["jumlah"] for r in rows if r["trx"]["jenis"] == "Masuk")
        keluar = sum(r["trx"]["jumlah"] for r in rows if r["trx"]["jenis"] == "Keluar")
        akhir = opening + masuk - keluar
        self.kpis[0].set(num(opening), f"per {tgl_pendek(start) if start else 'awal'}")
        self.kpis[1].set(num(masuk), f"{sum(1 for r in rows if r['trx']['jenis'] == 'Masuk')} transaksi", T.SUCCESS)
        self.kpis[2].set(num(keluar), f"{sum(1 for r in rows if r['trx']['jenis'] == 'Keluar')} transaksi", T.PRIMARY)
        self.kpis[3].set(num(akhir), f"= {num(opening)} + {num(masuk)} - {num(keluar)}")

        self.tree.delete(*self.tree.get_children())
        self.tree.insert("", "end", iid="__awal", tags=("total",), values=(
            tgl_pendek(start) if start else "Awal", "", "", "Saldo awal periode", "", "", num(opening), "", ""))
        for r in rows:
            t = r["trx"]
            self.tree.insert("", "end", iid=t["id"], tags=("masuk" if t["jenis"] == "Masuk" else "keluar",), values=(
                t["tanggal"], st.observation_day(t["tanggal"]), t["id"], t["alasan"],
                num(t["jumlah"]) if t["jenis"] == "Masuk" else "", num(t["jumlah"]) if t["jenis"] == "Keluar" else "",
                num(r["saldo"]), t.get("user", ""), t.get("catatan", "")))
        self.tree.insert("", "end", iid="__akhir", tags=("total",), values=(
            "Total", "", "", "Saldo akhir periode", num(masuk), num(keluar), num(akhir), "", ""))
        self.tree.configure(height=min(22, max(6, len(rows) + 2)))
        self.chart.render(lambda fig: self.draw(fig, p, opening, rows, start, end))

    def draw(self, fig, p, opening, rows, start, end):
        ax = fig.add_subplot(111)
        style_axes(ax)
        if start is None:
            start = parse_date(rows[0]["trx"]["tanggal"]) if rows else self.store.observation_start()
        end = end or ref_today()
        if (end - start).days > 400:
            start = end - dt.timedelta(days=400)
        days, saldo, masuk, keluar = [], [], [], []
        per_day = defaultdict(lambda: [0, 0, None])
        for r in rows:
            t = r["trx"]
            row = per_day[t["tanggal"]]
            row[0 if t["jenis"] == "Masuk" else 1] += t["jumlah"]
            row[2] = r["saldo"]
        cur = opening
        d = start
        while d <= end:
            row = per_day.get(d.isoformat())
            if row and row[2] is not None:
                cur = row[2]
            days.append(d)
            saldo.append(cur)
            masuk.append(row[0] if row else 0)
            keluar.append(row[1] if row else 0)
            d += dt.timedelta(days=1)
        x = list(range(len(days)))
        ax.bar([i - 0.2 for i in x], masuk, width=0.4, color=T.SUCCESS, alpha=0.55, label="Masuk", zorder=2)
        ax.bar([i + 0.2 for i in x], keluar, width=0.4, color=T.PRIMARY, alpha=0.55, label="Keluar", zorder=2)
        ax2 = ax.twinx()
        ax2.plot(x, saldo, color=T.INFO, linewidth=2, marker="o", markersize=3, label="Saldo", zorder=3)
        ax2.axhline(p["stok_min"], color=T.DANGER, linestyle="--", linewidth=1.2, label="Minimum")
        ax2.set_ylim(0, max(saldo + [p["stok_min"], 1]) * 1.2)
        for side in ("top", "left"):
            ax2.spines[side].set_visible(False)
        ax2.spines["right"].set_color(T.BORDER)
        ax2.tick_params(colors=T.INFO, labelsize=8)
        n = len(days)
        step = 1 if n <= 14 else (2 if n <= 31 else max(1, n // 15))
        ax.set_xticks(x[::step])
        ax.set_xticklabels([f"{d.day} {BULAN_PENDEK[d.month - 1]}" for d in days][::step], fontsize=7,
                           rotation=0 if n <= 10 else 45)
        ax.grid(axis="y", color="#E4F0E7", zorder=0)
        h1, l1 = ax.get_legend_handles_labels()
        h2, l2 = ax2.get_legend_handles_labels()
        ax.legend(h1 + h2, l1 + l2, loc="upper left", fontsize=8, frameon=False, ncol=4)

    def open_trx(self):
        sel = self.tree.selection()
        t = self.store.find_transaction(sel[0]) if sel else None
        if t:
            TrxDetailDialog(self, self.app, t, self.refresh)

    def card_text(self):
        p = self.store.products[self.kode]
        start, end = self.from_field.get_date(), self.to_field.get_date()
        opening, rows = self.store.ledger(self.kode, start, end)
        w = 78
        lines = [self.store.settings["nama_usaha"].upper().center(w), "KARTU STOK".center(w), "=" * w,
                 f"Kode barang : {p['kode']}", f"Nama barang : {p['nama']}",
                 f"Kategori    : {p['kategori']}    Satuan: {p['satuan']}",
                 f"Stok minimum: {num(p['stok_min'])}    Harga/unit: {rp(p['harga'])}",
                 f"Periode     : {start.isoformat() if start else 'awal'} s.d. {end.isoformat() if end else 'sekarang'}",
                 "-" * w, f"{'Tanggal':<11}{'Ket.':<22}{'Masuk':>8}{'Keluar':>8}{'Saldo':>9}  Petugas", "-" * w,
                 f"{'':<11}{'Saldo awal':<22}{'':>8}{'':>8}{num(opening):>9}"]
        masuk = keluar = 0
        for r in rows:
            t = r["trx"]
            m = t["jumlah"] if t["jenis"] == "Masuk" else 0
            k = t["jumlah"] if t["jenis"] == "Keluar" else 0
            masuk += m
            keluar += k
            lines.append(f"{t['tanggal']:<11}{trunc(t['alasan'], 21):<22}{(num(m) if m else ''):>8}"
                         f"{(num(k) if k else ''):>8}{num(r['saldo']):>9}  {t.get('user', '')}")
        lines += ["-" * w, f"{'':<11}{'Total':<22}{num(masuk):>8}{num(keluar):>8}{num(opening + masuk - keluar):>9}",
                  "=" * w, f"Dicetak {now_str()} oleh {self.app.user}"]
        return "\n".join(lines)

    def show_text(self):
        if not self.kode:
            return
        TextViewer(self, "Kartu stok", self.card_text(), f"kartu_stok_{self.kode}.txt", self.store.product_label(self.kode),
                   width=760, height=680)

    def export(self):
        if not self.kode:
            return
        start, end = self.from_field.get_date(), self.to_field.get_date()
        opening, rows = self.store.ledger(self.kode, start, end)
        data = [["", "", "Saldo awal periode", "", "", opening, "", ""]]
        for r in rows:
            t = r["trx"]
            data.append([t["tanggal"], self.store.observation_day(t["tanggal"]), t["id"], t["alasan"],
                         t["jumlah"] if t["jenis"] == "Masuk" else "", t["jumlah"] if t["jenis"] == "Keluar" else "",
                         r["saldo"], t.get("user", "")])
        path = export_csv(self, f"kartu_stok_{self.kode}.csv",
                          ["Tanggal", "Hari ke-", "No. Transaksi", "Keterangan", "Masuk", "Keluar", "Saldo", "Petugas"], data)
        if path:
            Toast.show(self, "Kartu stok diekspor", "success")

    def focus_search(self):
        self.combo.focus_set()

    def on_show(self):
        self.fill_choices()
        self.apply_preset()
        self.scroll.scroll_top()


# ==============================================================================
#  HALAMAN STOCK OPNAME
# ==============================================================================
class OpnamePage(tk.Frame):
    title = "Stock opname"
    subtitle = "Cocokkan stok fisik di rak dengan stok di sistem, lalu terapkan selisihnya"

    def __init__(self, master, app):
        super().__init__(master, bg=T.BG)
        self.app, self.store = app, app.store
        self.catatan_var = tk.StringVar()
        self.counts = {}
        self.sistem = {}
        self.opname_id = None
        self.editor = None
        pad = px(22)

        bar, row = toolbar(self)
        bar.pack(fill="x", padx=pad, pady=(px(18), px(8)))
        tk.Label(row, text="Tanggal hitung", font=F(10, "bold"), bg=T.CARD, fg=T.TEXT).pack(side="left")
        self.date = DateField(row, self.store, bg=T.CARD, width=11, on_change=self.on_date)
        self.date.pack(side="left", padx=(px(8), px(14)))
        tk.Label(row, text="Catatan", font=F(10, "bold"), bg=T.CARD, fg=T.TEXT).pack(side="left")
        styled_entry(row, self.catatan_var, width=26).pack(side="left", ipady=px(5), padx=(px(8), 0))
        RoundButton(row, "Terapkan selisih", self.apply, bg=T.SUCCESS, padx=14, pady=7).pack(side="right")
        RoundButton(row, "Simpan draft", self.save_draft, bg=T.ACCENT, padx=14, pady=7).pack(side="right", padx=px(8))
        row2 = tk.Frame(bar, bg=T.CARD)
        row2.pack(fill="x", padx=px(16), pady=(0, px(12)))
        RoundButton(row2, "Isi sesuai sistem", self.fill_all_system, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=12,
                    pady=6).pack(side="left")
        RoundButton(row2, "Input jumlah fisik", self.edit_selected, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=12,
                    pady=6).pack(side="left", padx=px(6))
        RoundButton(row2, "Kosongkan hitungan", self.clear_counts, bg=T.DANGER_SOFT, fg=T.DANGER, padx=12,
                    pady=6).pack(side="left")
        self.progress = tk.Label(row2, text="", font=F(10, "bold"), bg=T.CARD, fg=T.MUTED)
        self.progress.pack(side="right")

        table = card_frame(self)
        table.pack(fill="both", expand=True, padx=pad, pady=(0, px(8)))
        wrap, self.tree = make_tree(table, [
            ("kode", "Kode", 70, "center"), ("nama", "Barang", 250, "w"), ("sat", "Satuan", 70, "center"),
            ("sistem", "Stok sistem", 90, "e"), ("fisik", "Hitungan fisik", 100, "e"), ("selisih", "Selisih", 80, "e"),
            ("nilai", "Nilai selisih", 110, "e"), ("status", "Status", 120, "center")], height=10)
        wrap.pack(fill="both", expand=True, padx=px(8), pady=px(8))
        self.tree.bind("<Double-1>", self.on_double)
        self.tree.bind("<Return>", lambda e: self.edit_selected())
        self.tree.bind("<F2>", lambda e: self.edit_selected())

        hist = card_frame(self)
        hist.pack(fill="x", padx=pad, pady=(0, px(16)))
        head = tk.Frame(hist, bg=T.CARD)
        head.pack(fill="x", padx=px(16), pady=(px(12), px(4)))
        section_title(head, "Riwayat opname", size=11).pack(side="left")
        flat_button(head, "Hapus draft", self.delete_draft, bg=T.DANGER_SOFT, fg=T.DANGER, font=F(9, "bold"),
                    padx=px(10), pady=px(3)).pack(side="right")
        flat_button(head, "Lihat detail", self.show_detail, bg=T.PRIMARY_SOFT, fg=T.TEXT, font=F(9, "bold"),
                    padx=px(10), pady=px(3)).pack(side="right", padx=px(6))
        flat_button(head, "Muat draft", self.load_draft, bg=T.PRIMARY_SOFT, fg=T.TEXT, font=F(9, "bold"),
                    padx=px(10), pady=px(3)).pack(side="right")
        wrap, self.htree = make_tree(hist, [
            ("id", "No. opname", 140, "w"), ("tgl", "Tanggal", 90, "center"), ("user", "Petugas", 90, "center"),
            ("n", "Barang", 60, "e"), ("plus", "Lebih", 60, "e"), ("minus", "Kurang", 60, "e"),
            ("status", "Status", 90, "center"), ("cat", "Catatan", 240, "w")], height=4)
        wrap.pack(fill="x", padx=px(16), pady=(0, px(12)))
        self.htree.bind("<Double-1>", lambda e: self.show_detail())

    # ---------- data hitungan ----------
    def on_date(self):
        if hasattr(self, "tree"):
            self.recompute_system()
            self.refresh_table()

    def recompute_system(self):
        d = self.date.iso() or today_iso()
        self.sistem = {p["kode"]: self.store.stock_on(p["kode"], d)
                       for p in self.store.sorted_products(active_only=True)}

    def refresh_table(self):
        keep = self.tree.selection()
        self.tree.delete(*self.tree.get_children())
        counted, plus, minus, nilai = 0, 0, 0, 0
        for p in self.store.sorted_products(active_only=True):
            k = p["kode"]
            sis = self.sistem.get(k, 0)
            fis = self.counts.get(k)
            if fis is None:
                sel, status, tag, nl = "", "Belum dihitung", "", ""
            else:
                counted += 1
                d = fis - sis
                sel = f"{d:+d}" if d else "0"
                if d > 0:
                    plus += d
                    status, tag = "Lebih", "masuk"
                elif d < 0:
                    minus += -d
                    status, tag = "Kurang", "habis"
                else:
                    status, tag = "Sesuai", ""
                nilai += d * p["harga"]
                nl = rp(d * p["harga"])
            self.tree.insert("", "end", iid=k, tags=(tag,) if tag else (),
                             values=(k, p["nama"], p["satuan"], num(sis), "" if fis is None else num(fis), sel, nl,
                                     status))
        zebra(self.tree)
        for iid in keep:
            if self.tree.exists(iid):
                self.tree.selection_set(iid)
        total = len(self.sistem)
        self.progress.configure(
            text=f"Dihitung {counted}/{total}  •  Lebih {plus}  •  Kurang {minus}  •  Nilai selisih {rp(nilai)}",
            fg=T.SUCCESS if counted == total and total else T.MUTED)

    def refresh_history(self):
        self.htree.delete(*self.htree.get_children())
        for o in sorted(self.store.opnames, key=lambda o: o["waktu"], reverse=True):
            plus = sum(max(0, i.get("selisih", 0)) for i in o["items"])
            minus = sum(max(0, -i.get("selisih", 0)) for i in o["items"])
            self.htree.insert("", "end", iid=o["id"], values=(o["id"], o["tanggal"], o.get("user", ""),
                                                              len(o["items"]), plus, minus, o["status"],
                                                              o.get("catatan", "")))
        zebra(self.htree)

    # ---------- penyuntingan ----------
    def on_double(self, event):
        iid = self.tree.identify_row(event.y)
        if iid:
            self.tree.selection_set(iid)
            self.begin_edit(iid)

    def edit_selected(self):
        sel = self.tree.selection()
        if not sel:
            Toast.show(self, "Pilih barang pada tabel", "warn")
            return
        self.begin_edit(sel[0])

    def begin_edit(self, iid):
        self.end_edit(commit=False)
        self.tree.see(iid)
        self.tree.update_idletasks()
        bbox = self.tree.bbox(iid, "#5")
        if not bbox:
            return
        x, y, w, h = bbox
        var = tk.StringVar(value="" if self.counts.get(iid) is None else str(self.counts[iid]))
        ent = tk.Entry(self.tree, textvariable=var, justify="right", font=F(10, "bold"), bd=1, relief="solid",
                       bg=T.INPUT, fg=T.TEXT, insertbackground=T.TEXT)
        ent.place(x=x, y=y, width=w, height=h)
        ent.focus_set()
        ent.select_range(0, "end")
        ent.bind("<Return>", lambda e: self.commit(iid, ent, var, advance=True))
        ent.bind("<Tab>", lambda e: (self.commit(iid, ent, var, advance=True), "break")[1])
        ent.bind("<Escape>", lambda e: self.end_edit(commit=False))
        ent.bind("<FocusOut>", lambda e: self.commit(iid, ent, var, advance=False))
        self.editor = ent

    def end_edit(self, commit=False):
        if self.editor is not None:
            try:
                self.editor.destroy()
            except tk.TclError:
                pass
            self.editor = None

    def commit(self, iid, ent, var, advance):
        if self.editor is not ent:
            return
        text = var.get().strip()
        self.end_edit()
        self.counts[iid] = parse_int(text) if text else None
        self.refresh_table()
        if advance:
            kids = list(self.tree.get_children())
            idx = kids.index(iid) + 1 if iid in kids else len(kids)
            if idx < len(kids):
                self.tree.selection_set(kids[idx])
                self.begin_edit(kids[idx])

    def fill_all_system(self):
        for k, v in self.sistem.items():
            self.counts.setdefault(k, None)
            if self.counts[k] is None:
                self.counts[k] = v
        self.refresh_table()

    def clear_counts(self):
        if self.counts and messagebox.askyesno("Kosongkan hitungan", "Hapus semua hitungan fisik yang sudah diinput?",
                                               parent=self):
            self.counts = {}
            self.opname_id = None
            self.refresh_table()

    # ---------- simpan & terapkan ----------
    def collect_items(self):
        items = []
        for p in self.store.sorted_products(active_only=True):
            k = p["kode"]
            if self.counts.get(k) is None:
                continue
            sis = self.sistem.get(k, 0)
            items.append({"kode": k, "nama": p["nama"], "sistem": sis, "fisik": self.counts[k],
                          "selisih": self.counts[k] - sis})
        return items

    def check_ready(self):
        if not self.date.valid():
            Toast.show(self, "Tanggal hitung tidak valid atau di masa depan", "error")
            return None
        items = self.collect_items()
        if not items:
            Toast.show(self, "Belum ada hitungan fisik yang diinput", "warn")
            return None
        return items

    def persist(self, items, status="Draft"):
        if self.opname_id and self.store.find_opname(self.opname_id):
            o = self.store.find_opname(self.opname_id)
            o.update({"tanggal": self.date.iso(), "items": items, "catatan": self.catatan_var.get().strip(),
                      "waktu": now_str(), "user": self.app.user})
            self.store.save()
            return o
        o = self.store.create_opname(self.date.iso(), self.app.user, self.catatan_var.get().strip(), items, status)
        self.opname_id = o["id"]
        return o

    def save_draft(self):
        items = self.check_ready()
        if items is None:
            return
        o = self.persist(items)
        self.refresh_history()
        Toast.show(self, f"Draft {o['id']} disimpan", "success")

    def apply(self):
        if not self.app.can("terapkan_opname"):
            Toast.show(self, "Hanya Admin yang boleh menerapkan opname. Simpan sebagai draft.", "error", ms=4500)
            return
        items = self.check_ready()
        if items is None:
            return
        diff = [i for i in items if i["selisih"] != 0]
        if not diff:
            Toast.show(self, "Semua hitungan sesuai sistem, tidak ada penyesuaian", "info")
        msg = (f"Terapkan hasil opname tanggal {self.date.iso()}?\n"
               f"{len(items)} barang dihitung, {len(diff)} memiliki selisih.\n"
               "Selisih dicatat sebagai transaksi 'Penyesuaian opname' dan tidak bisa diulang untuk draft yang sama.")
        if not messagebox.askyesno("Terapkan opname", msg, parent=self):
            return
        o = self.persist(items)
        try:
            plus, minus = self.store.apply_opname(o["id"], self.app.user)
        except ValueError as exc:
            Toast.show(self, str(exc), "error", ms=5000)
            return
        self.counts, self.opname_id = {}, None
        self.catatan_var.set("")
        self.recompute_system()
        self.refresh_table()
        self.refresh_history()
        self.app.update_alerts()
        Toast.show(self, f"Opname diterapkan: {plus} penambahan, {minus} pengurangan", "success")

    # ---------- riwayat ----------
    def selected_opname(self):
        sel = self.htree.selection()
        return self.store.find_opname(sel[0]) if sel else None

    def load_draft(self):
        o = self.selected_opname()
        if not o:
            Toast.show(self, "Pilih opname pada riwayat", "warn")
            return
        if o["status"] == "Diterapkan":
            Toast.show(self, "Opname yang sudah diterapkan tidak bisa diubah", "warn")
            return
        self.opname_id = o["id"]
        self.date.set_date(parse_date(o["tanggal"]))
        self.catatan_var.set(o.get("catatan", ""))
        self.counts = {i["kode"]: i["fisik"] for i in o["items"]}
        self.recompute_system()
        self.refresh_table()
        Toast.show(self, f"Draft {o['id']} dimuat", "success")

    def delete_draft(self):
        o = self.selected_opname()
        if not o:
            Toast.show(self, "Pilih opname pada riwayat", "warn")
            return
        if o["status"] == "Diterapkan":
            Toast.show(self, "Opname yang sudah diterapkan tidak bisa dihapus", "warn")
            return
        if messagebox.askyesno("Hapus draft", f"Hapus draft {o['id']}?", parent=self):
            self.store.delete_opname(o["id"], self.app.user)
            if self.opname_id == o["id"]:
                self.opname_id = None
            self.refresh_history()

    def show_detail(self):
        o = self.selected_opname()
        if not o:
            Toast.show(self, "Pilih opname pada riwayat", "warn")
            return
        w = 74
        lines = [self.store.settings["nama_usaha"].upper().center(w), "BERITA ACARA STOCK OPNAME".center(w),
                 "=" * w, f"No. opname : {o['id']}", f"Tanggal    : {o['tanggal']}", f"Petugas    : {o.get('user', '-')}",
                 f"Status     : {o['status']}", f"Catatan    : {o.get('catatan') or '-'}", "-" * w,
                 f"{'Kode':<8}{'Barang':<32}{'Sistem':>9}{'Fisik':>9}{'Selisih':>9}", "-" * w]
        for i in o["items"]:
            sel = i["fisik"] - i["sistem"] if o["status"] != "Diterapkan" else i.get("selisih", 0)
            lines.append(f"{i['kode']:<8}{trunc(i['nama'], 31):<32}{num(i['sistem']):>9}{num(i['fisik']):>9}{sel:>+9d}")
        lines += ["=" * w, f"Dicetak {now_str()}"]
        TextViewer(self, "Detail stock opname", "\n".join(lines), f"{o['id']}.txt", o["id"], width=720, height=620)

    def on_show(self):
        self.recompute_system()
        self.refresh_table()
        self.refresh_history()


# ==============================================================================
#  PESANAN PRODUKSI / PEMBELIAN
# ==============================================================================
class OrderDialog(Modal):
    """Buat atau ubah pesanan produksi/pembelian."""

    def __init__(self, master, app, order, on_done, prefill=None):
        super().__init__(master, "Ubah pesanan" if order else "Buat pesanan baru", 680, 700,
                         "Rencana pembelian untuk mengisi stok")
        self.app, self.store, self.order, self.on_done = app, app.store, order, on_done
        o = order or {}
        self.items = [dict(i) for i in (o.get("items") or prefill or [])]
        self.jenis_var = tk.StringVar(value=o.get("jenis", "Pembelian"))
        self.supplier_var = tk.StringVar(value=o.get("supplier", self.store.supplier_names()[:1] and self.store.supplier_names()[0] or ""))
        self.catatan_var = tk.StringVar(value=o.get("catatan", ""))
        self.pick_var = tk.StringVar()
        self.qty_var = tk.StringVar(value="10")
        form = tk.Frame(self.body, bg=T.CARD)
        form.pack(fill="x")
        form.grid_columnconfigure(1, weight=1)
        self.date = DateField(form, self.store, value=parse_date(o.get("tanggal")) or dt.date.today(), bg=T.CARD,
                              allow_future=True)
        grid_field(form, 0, "Tanggal pesanan", self.date, ipady=0, sticky="w")
        grid_field(form, 1, "Jenis", Segmented(form, ORDER_JENIS, self.jenis_var, padx=16, pady=5), ipady=0, sticky="w")
        grid_field(form, 2, "Sumber / pemasok", ttk.Combobox(form, textvariable=self.supplier_var,
                                                           values=self.store.supplier_names(), font=F(10)), ipady=4)
        grid_field(form, 3, "Catatan", styled_entry(form, self.catatan_var, width=40))

        tk.Label(self.body, text="Barang yang dipesan", font=F(10, "bold"), bg=T.CARD, fg=T.TEXT, anchor="w").pack(
            fill="x", pady=(px(10), px(4)))
        add = tk.Frame(self.body, bg=T.CARD)
        add.pack(fill="x")
        self.combo = SearchCombo(add, self.store.product_choices(), textvariable=self.pick_var, width=38)
        self.combo.pack(side="left", ipady=px(3))
        styled_entry(add, self.qty_var, width=7, justify="center").pack(side="left", padx=px(6), ipady=px(5))
        RoundButton(add, "Tambah", self.add_item, bg=T.ACCENT, padx=14, pady=6).pack(side="left")
        RoundButton(add, "Isi dari saran", self.fill_suggest, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=12, pady=6).pack(
            side="right")
        wrap, self.tree = make_tree(self.body, [
            ("kode", "Kode", 70, "center"), ("nama", "Barang", 300, "w"), ("qty", "Jumlah", 80, "e"),
            ("nilai", "Perkiraan nilai", 120, "e")], height=7)
        wrap.pack(fill="both", expand=True, pady=(px(8), 0))
        row = tk.Frame(self.body, bg=T.CARD)
        row.pack(fill="x", pady=(px(6), 0))
        flat_button(row, "Hapus baris", self.remove_item, bg=T.DANGER_SOFT, fg=T.DANGER, font=F(9, "bold"),
                    padx=px(10), pady=px(3)).pack(side="left")
        self.total_lbl = tk.Label(row, text="", font=F(10, "bold"), bg=T.CARD, fg=T.PRIMARY)
        self.total_lbl.pack(side="right")
        self.err = tk.Label(self.body, text="", fg=T.DANGER, bg=T.CARD, font=F(9), anchor="w")
        self.err.pack(fill="x", pady=(px(4), 0))
        actions = self.actions_bar()
        RoundButton(actions, "Batal", self.destroy, bg=T.PRIMARY_SOFT, fg=T.TEXT).pack(side="left")
        RoundButton(actions, "Simpan pesanan", self.save).pack(side="right")
        self.refresh_items()
        self.present()

    def refresh_items(self):
        self.tree.delete(*self.tree.get_children())
        total = 0
        for it in self.items:
            p = self.store.products.get(it["kode"])
            if not p:
                continue
            nilai = it["qty"] * p["hpp"]
            total += nilai
            self.tree.insert("", "end", iid=it["kode"], values=(it["kode"], p["nama"], num(it["qty"]), rp(nilai)))
        zebra(self.tree)
        self.total_lbl.configure(text=f"{len(self.items)} barang  •  Perkiraan biaya (HPP) {rp(total)}")

    def add_item(self):
        kode = Store.kode_from_choice(self.pick_var.get())
        qty = parse_int(self.qty_var.get())
        if kode not in self.store.products:
            self.err.configure(text="Pilih barang dari daftar.")
            return
        if qty <= 0:
            self.err.configure(text="Jumlah harus lebih dari 0.")
            return
        self.err.configure(text="")
        for it in self.items:
            if it["kode"] == kode:
                it["qty"] += qty
                break
        else:
            self.items.append({"kode": kode, "qty": qty, "diterima": 0})
        self.pick_var.set("")
        self.refresh_items()

    def remove_item(self):
        sel = self.tree.selection()
        if sel:
            self.items = [i for i in self.items if i["kode"] != sel[0]]
            self.refresh_items()

    def fill_suggest(self):
        added = 0
        for r in self.store.reorder_table():
            if r["saran"] > 0 and not any(i["kode"] == r["kode"] for i in self.items):
                self.items.append({"kode": r["kode"], "qty": r["saran"], "diterima": 0})
                added += 1
        if not added:
            self.err.configure(text="Tidak ada saran tambahan; semua stok aman atau sudah masuk daftar.")
        else:
            self.err.configure(text="")
        self.refresh_items()

    def save(self):
        if not self.items:
            self.err.configure(text="Tambahkan minimal satu barang.")
            return
        if not self.date.get_date():
            self.err.configure(text="Tanggal pesanan tidak valid.")
            return
        data = {"tanggal": self.date.iso(), "jenis": self.jenis_var.get(), "supplier": self.supplier_var.get().strip(),
                "catatan": self.catatan_var.get().strip(), "items": self.items}
        try:
            if self.order:
                self.store.update_order(self.order["id"], data, self.app.user)
            else:
                self.store.add_order(data, self.app.user)
        except ValueError as exc:
            self.err.configure(text=str(exc))
            return
        self.on_done()
        self.destroy()


class ReceiveOrderDialog(Modal):
    """Konfirmasi penerimaan pesanan: membuat transaksi Masuk otomatis."""

    def __init__(self, master, app, order, on_done):
        super().__init__(master, "Terima pesanan", 560, 580, f"{order['id']}  •  {order['jenis']}")
        self.app, self.store, self.order, self.on_done = app, app.store, order, on_done
        self.vars = {}
        top = tk.Frame(self.body, bg=T.CARD)
        top.pack(fill="x")
        tk.Label(top, text="Tanggal diterima", font=F(10, "bold"), bg=T.CARD, fg=T.TEXT).pack(side="left")
        self.date = DateField(top, self.store, bg=T.CARD, width=11)
        self.date.pack(side="left", padx=px(10))
        muted_label(self.body, "Ubah jumlah bila yang diterima berbeda dari yang dipesan.").pack(
            anchor="w", pady=(px(8), px(4)))
        grid = tk.Frame(self.body, bg=T.CARD, highlightthickness=1, highlightbackground=T.BORDER)
        grid.pack(fill="both", expand=True)
        grid.columnconfigure(1, weight=1)
        for c, head in enumerate(("Kode", "Barang", "Dipesan", "Diterima")):
            tk.Label(grid, text=head, font=F(9, "bold"), bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=px(8), pady=px(6),
                     anchor="w").grid(row=0, column=c, sticky="ew")
        for r, it in enumerate(order["items"], start=1):
            p = self.store.products.get(it["kode"], {"nama": it["kode"]})
            tk.Label(grid, text=it["kode"], font=F(9), bg=T.CARD, fg=T.TEXT, padx=px(8)).grid(row=r, column=0, pady=px(4))
            tk.Label(grid, text=p["nama"], font=F(9), bg=T.CARD, fg=T.TEXT, anchor="w", padx=px(8)).grid(
                row=r, column=1, sticky="w")
            tk.Label(grid, text=num(it["qty"]), font=F(9, "bold"), bg=T.CARD, fg=T.TEXT, padx=px(8)).grid(row=r, column=2)
            var = tk.StringVar(value=str(it["qty"]))
            self.vars[it["kode"]] = var
            styled_entry(grid, var, width=8, justify="center").grid(row=r, column=3, padx=px(8), ipady=px(3))
        self.err = tk.Label(self.body, text="", fg=T.DANGER, bg=T.CARD, font=F(9), anchor="w", wraplength=px(500),
                            justify="left")
        self.err.pack(fill="x", pady=(px(8), 0))
        actions = self.actions_bar()
        RoundButton(actions, "Batal", self.destroy, bg=T.PRIMARY_SOFT, fg=T.TEXT).pack(side="left")
        RoundButton(actions, "Terima & tambah stok", self.save, bg=T.SUCCESS).pack(side="right")
        self.present()

    def save(self):
        if not self.date.valid():
            self.err.configure(text="Tanggal tidak valid atau di masa depan.")
            return
        qtys = {k: parse_int(v.get()) for k, v in self.vars.items()}
        try:
            lines = self.store.receive_order(self.order["id"], self.date.iso(), qtys, self.app.user)
        except ValueError as exc:
            self.err.configure(text=str(exc))
            return
        self.destroy()
        self.on_done(len(lines))


class PesananPage(tk.Frame):
    title = "Pesanan & pembelian"
    subtitle = "Rencanakan pembelian ke pemasok, lalu terima untuk menambah stok"

    def __init__(self, master, app):
        super().__init__(master, bg=T.BG)
        self.app, self.store = app, app.store
        self.status_var = tk.StringVar(value="Aktif")
        pad = px(22)
        specs = [("📝", "Draft", T.MUTED, T.PRIMARY_SOFT), ("🚚", "Sedang dipesan", T.INFO, T.INFO_SOFT),
                 ("✅", "Diterima", T.SUCCESS, T.SUCCESS_SOFT), ("📦", "Unit dalam pesanan", T.WARN, T.WARN_SOFT)]
        grid, self.kpis = kpi_grid(self, specs)
        grid.pack(fill="x", padx=pad, pady=(px(14), px(4)))

        bar, row = toolbar(self)
        bar.pack(fill="x", padx=pad, pady=px(8))
        Segmented(row, ["Aktif", "Semua", "Diterima", "Dibatalkan"], self.status_var, command=self.refresh,
                  padx=12, pady=4).pack(side="left")
        RoundButton(row, "＋ Buat pesanan", self.add, bg=T.SUCCESS, padx=14, pady=7).pack(side="right")
        RoundButton(row, "Saran otomatis", self.suggest, bg=T.ACCENT, padx=14, pady=7).pack(side="right", padx=px(8))
        row2 = tk.Frame(bar, bg=T.CARD)
        row2.pack(fill="x", padx=px(16), pady=(0, px(12)))
        for text, cmd, bg, fg in (("Ubah", self.edit, T.PRIMARY_SOFT, T.TEXT), ("Tandai dipesan", self.mark_ordered, T.INFO_SOFT, T.INFO),
                                  ("Terima barang", self.receive, T.SUCCESS_SOFT, T.SUCCESS),
                                  ("Batalkan", self.cancel, T.WARN_SOFT, T.WARN), ("Hapus", self.delete, T.DANGER_SOFT, T.DANGER)):
            RoundButton(row2, text, cmd, bg=bg, fg=fg, padx=12, pady=6).pack(side="left", padx=(0, px(6)))

        self.columnconfigure(0, weight=1)
        table = card_frame(self)
        table.pack(fill="both", expand=True, padx=pad, pady=(0, px(8)))
        wrap, self.tree = make_tree(table, [
            ("id", "No. pesanan", 130, "w"), ("tgl", "Tanggal", 90, "center"), ("jenis", "Jenis", 80, "center"),
            ("sumber", "Sumber", 200, "w"), ("n", "Barang", 60, "e"), ("unit", "Unit", 70, "e"),
            ("terima", "Diterima", 90, "center"), ("status", "Status", 90, "center"), ("cat", "Catatan", 220, "w")],
            height=8)
        wrap.pack(fill="both", expand=True, padx=px(8), pady=px(8))
        self.tree.bind("<<TreeviewSelect>>", lambda e: self.show_items())
        self.tree.bind("<Double-1>", lambda e: self.edit())
        self.tree.tag_configure("dipesan", foreground=T.INFO)
        self.tree.tag_configure("diterima", foreground=T.SUCCESS)

        det = card_frame(self)
        det.pack(fill="x", padx=pad, pady=(0, px(16)))
        section_title(det, "Isi pesanan terpilih", size=11).pack(anchor="w", padx=px(16), pady=(px(12), px(4)))
        wrap, self.itree = make_tree(det, [
            ("kode", "Kode", 70, "center"), ("nama", "Barang", 280, "w"), ("qty", "Dipesan", 80, "e"),
            ("terima", "Diterima", 80, "e"), ("stok", "Stok kini", 80, "e"), ("min", "Minimum", 80, "e")], height=4)
        wrap.pack(fill="x", padx=px(16), pady=(0, px(12)))

    def refresh(self):
        flt = self.status_var.get()
        self.tree.delete(*self.tree.get_children())
        for o in sorted(self.store.orders, key=lambda o: (o["tanggal"], o["id"]), reverse=True):
            if flt == "Aktif" and o["status"] not in ("Draft", "Dipesan"):
                continue
            if flt in ("Diterima", "Dibatalkan") and o["status"] != flt:
                continue
            tag = {"Dipesan": "dipesan", "Diterima": "diterima", "Dibatalkan": "batal"}.get(o["status"], "")
            self.tree.insert("", "end", iid=o["id"], tags=(tag,) if tag else (), values=(
                o["id"], o["tanggal"], o["jenis"], o.get("supplier", ""), len(o["items"]),
                num(sum(i["qty"] for i in o["items"])), o.get("tgl_diterima") or "-", o["status"],
                o.get("catatan", "")))
        zebra(self.tree)
        orders = self.store.orders
        self.kpis[0].set(str(sum(1 for o in orders if o["status"] == "Draft")), "belum dikirim")
        self.kpis[1].set(str(sum(1 for o in orders if o["status"] == "Dipesan")), "menunggu penerimaan")
        self.kpis[2].set(str(sum(1 for o in orders if o["status"] == "Diterima")), "sudah menambah stok", T.SUCCESS)
        open_units = sum(i["qty"] for o in orders if o["status"] in ("Draft", "Dipesan") for i in o["items"])
        self.kpis[3].set(num(open_units), "unit belum diterima")
        self.show_items()

    def selected(self):
        sel = self.tree.selection()
        return self.store.find_order(sel[0]) if sel else None

    def show_items(self):
        self.itree.delete(*self.itree.get_children())
        o = self.selected()
        if not o:
            return
        for it in o["items"]:
            p = self.store.products.get(it["kode"])
            if not p:
                continue
            self.itree.insert("", "end", values=(it["kode"], p["nama"], num(it["qty"]), num(it.get("diterima", 0)),
                                                 num(self.store.stock_of(it["kode"])), num(p["stok_min"])))
        zebra(self.itree)

    def need(self):
        o = self.selected()
        if not o:
            Toast.show(self, "Pilih pesanan dulu", "warn")
        return o

    def after_change(self, msg=None):
        self.refresh()
        self.app.update_alerts()
        if msg:
            Toast.show(self, msg, "success")

    def add(self):
        OrderDialog(self, self.app, None, lambda: self.after_change("Pesanan dibuat"))

    def new_item(self):
        self.add()

    def suggest(self):
        items = [{"kode": r["kode"], "qty": r["saran"], "diterima": 0} for r in self.store.reorder_table() if r["saran"] > 0]
        if not items:
            Toast.show(self, "Semua stok aman, tidak ada saran pesanan", "info")
            return
        OrderDialog(self, self.app, None, lambda: self.after_change("Pesanan dari saran dibuat"), prefill=items)

    def edit(self):
        o = self.need()
        if not o:
            return
        if o["status"] in ("Diterima", "Dibatalkan"):
            Toast.show(self, "Pesanan selesai tidak bisa diubah", "warn")
            return
        OrderDialog(self, self.app, o, lambda: self.after_change("Pesanan diperbarui"))

    def mark_ordered(self):
        o = self.need()
        if not o:
            return
        try:
            self.store.set_order_status(o["id"], "Dipesan", self.app.user)
        except ValueError as exc:
            Toast.show(self, str(exc), "error")
            return
        self.after_change("Pesanan ditandai sudah dipesan")

    def receive(self):
        o = self.need()
        if not o:
            return
        if o["status"] in ("Diterima", "Dibatalkan"):
            Toast.show(self, "Pesanan ini sudah selesai", "warn")
            return
        ReceiveOrderDialog(self, self.app, o, lambda n: self.after_change(f"Pesanan diterima, {n} barang menambah stok"))

    def cancel(self):
        o = self.need()
        if not o:
            return
        if messagebox.askyesno("Batalkan pesanan", f"Batalkan {o['id']}?", parent=self):
            try:
                self.store.set_order_status(o["id"], "Dibatalkan", self.app.user)
            except ValueError as exc:
                Toast.show(self, str(exc), "error")
                return
            self.after_change("Pesanan dibatalkan")

    def delete(self):
        o = self.need()
        if not o:
            return
        if not self.app.can("hapus_order"):
            Toast.show(self, "Hanya Admin yang boleh menghapus pesanan", "error")
            return
        if o["status"] not in ("Draft", "Dibatalkan"):
            Toast.show(self, "Hanya pesanan Draft/Dibatalkan yang bisa dihapus", "warn")
            return
        if messagebox.askyesno("Hapus pesanan", f"Hapus {o['id']}?", parent=self):
            self.store.delete_order(o["id"], self.app.user)
            self.after_change("Pesanan dihapus")

    def on_show(self):
        self.refresh()


# ==============================================================================
#  HALAMAN ANALISIS PERSEDIAAN
# ==============================================================================
class AnalisisPage(tk.Frame):
    title = "Analisis persediaan"
    subtitle = "Klasifikasi ABC, titik pesan ulang, perputaran, barang lambat, dan peramalan"

    TABS = ["ABC", "Pesan ulang", "Perputaran", "Barang lambat", "Peramalan"]

    def __init__(self, master, app):
        super().__init__(master, bg=T.BG)
        self.app, self.store = app, app.store
        self.tab_var = tk.StringVar(value="ABC")
        self.period_var = tk.StringVar(value="Observasi")
        pad = px(22)
        bar, row = toolbar(self)
        bar.pack(fill="x", padx=pad, pady=(px(18), px(8)))
        Segmented(row, self.TABS, self.tab_var, command=self.render_tab, padx=14, pady=6,
                  font=F(10, "bold")).pack(side="left")
        RoundButton(row, "Ekspor CSV", self.export, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=14, pady=7).pack(side="right")
        self.period_wrap = tk.Frame(row, bg=T.CARD)
        self.period_wrap.pack(side="right", padx=px(14))
        tk.Label(self.period_wrap, text="Periode", font=F(9), fg=T.MUTED, bg=T.CARD).pack(side="left", padx=(0, px(8)))
        Segmented(self.period_wrap, ["7 Hari", "14 Hari", "30 Hari", "Observasi"], self.period_var,
                  command=self.render_tab, padx=10, pady=4).pack(side="left")
        self.scroll = ScrollFrame(self, bg=T.BG)
        self.scroll.pack(fill="both", expand=True)
        self.export_data = ([], [])

    def period_range(self):
        today = ref_today()
        sel = self.period_var.get()
        if sel == "Observasi":
            return min(self.store.observation_start(), today), today
        return today - dt.timedelta(days=int(sel.split()[0]) - 1), today

    def clear(self):
        for w in self.scroll.inner.winfo_children():
            w.destroy()
        self.scroll.inner.columnconfigure(0, weight=1)
        self.scroll.inner.columnconfigure(1, weight=1)

    def note(self, row, text, title="Cara membaca"):
        pad = px(22)
        card = card_frame(self.scroll.inner)
        card.grid(row=row, column=0, columnspan=2, sticky="ew", padx=pad, pady=(px(4), px(22)))
        tk.Label(card, text=title, font=F(10, "bold"), fg=T.TEXT, bg=T.CARD, anchor="w").pack(
            fill="x", padx=px(16), pady=(px(12), 0))
        tk.Label(card, text=text, font=F(9), fg=T.MUTED, bg=T.CARD, anchor="w", justify="left",
                 wraplength=px(1000)).pack(fill="x", padx=px(16), pady=(px(2), px(12)))

    def table_card(self, row, title, columns, height=10, colspan=2):
        pad = px(22)
        card = card_frame(self.scroll.inner)
        card.grid(row=row, column=0, columnspan=colspan, sticky="ew", padx=pad, pady=px(8))
        section_title(card, title, size=11).pack(anchor="w", padx=px(16), pady=(px(14), px(6)))
        wrap, tree = make_tree(card, columns, height=height)
        wrap.pack(fill="x", padx=px(12), pady=(0, px(14)))
        for name, color in (("kelasA", T.SUCCESS), ("kelasB", T.WARN), ("kelasC", T.MUTED),
                            ("kritis", T.DANGER), ("pesan", T.WARN)):
            tree.tag_configure(name, foreground=color)
        return tree

    def kpi_row(self, row, specs):
        pad = px(22)
        grid, cards = kpi_grid(self.scroll.inner, specs, columns=len(specs))
        grid.grid(row=row, column=0, columnspan=2, sticky="ew", padx=pad, pady=(px(10), px(2)))
        return cards

    def chart(self, row, col, title, subtitle, span=1, height=280):
        pad = px(22)
        c = ChartCard(self.scroll.inner, title, subtitle, height=height)
        left = pad if col == 0 else px(7)
        right = pad if col + span >= 2 else px(7)
        c.grid(row=row, column=col, columnspan=span, sticky="nsew", padx=(left, right), pady=px(8))
        return c

    # ---------- pemilih tab ----------
    def render_tab(self):
        tab = self.tab_var.get()
        if tab in ("ABC", "Perputaran"):
            self.period_wrap.pack(side="right", padx=px(14))
        else:
            self.period_wrap.pack_forget()
        self.clear()
        {"ABC": self.tab_abc, "Pesan ulang": self.tab_reorder, "Perputaran": self.tab_turnover,
         "Barang lambat": self.tab_slow, "Peramalan": self.tab_forecast}[tab]()
        self.scroll.scroll_top()

    # ---------- ABC ----------
    def tab_abc(self):
        start, end = self.period_range()
        rows = self.store.abc_analysis(start, end)
        total = sum(r["nilai"] for r in rows)
        by = {"A": [0, 0.0], "B": [0, 0.0], "C": [0, 0.0]}
        for r in rows:
            by[r["kelas"]][0] += 1
            by[r["kelas"]][1] += r["nilai"]
        cards = self.kpi_row(0, [("🅰️", "Kelas A (vital)", T.SUCCESS, T.SUCCESS_SOFT),
                                 ("🅱️", "Kelas B (menengah)", T.WARN, T.WARN_SOFT),
                                 ("©️", "Kelas C (ringan)", T.MUTED, T.PRIMARY_SOFT),
                                 ("💵", "Total nilai pemakaian", T.PRIMARY, T.PRIMARY_SOFT)])
        for card, k in zip(cards[:3], "ABC"):
            n, v = by[k]
            card.set(f"{n} barang", f"{safe_div(v, total) * 100:.0f}% nilai  •  {rp(v)}")
        cards[3].set(rp(total), f"{tgl_pendek(start)} - {tgl_pendek(end)}")

        def draw(fig):
            ax = fig.add_subplot(111)
            style_axes(ax)
            if not total:
                note_axes(ax, "Belum ada penjualan pada periode ini")
                return
            names = [r["kode"] for r in rows]
            vals = [r["nilai"] for r in rows]
            colors = [{"A": T.SUCCESS, "B": T.WARN, "C": T.SUBTLE}[r["kelas"]] for r in rows]
            ax.bar(names, vals, color=colors, zorder=2)
            ax.yaxis.set_major_formatter(lambda v, _: rp_short(v))
            ax.grid(axis="y", color="#E4F0E7", zorder=0)
            ax2 = ax.twinx()
            ax2.plot(names, [r["kum"] for r in rows], color=T.INFO, marker="o", markersize=4, linewidth=1.8)
            ax2.axhline(80, color=T.SUCCESS, linestyle="--", linewidth=1)
            ax2.axhline(95, color=T.WARN, linestyle="--", linewidth=1)
            ax2.set_ylim(0, 105)
            for side in ("top", "left"):
                ax2.spines[side].set_visible(False)
            ax2.spines["right"].set_color(T.BORDER)
            ax2.tick_params(colors=T.INFO, labelsize=8)
            ax2.set_ylabel("% kumulatif", fontsize=8, color=T.INFO)

        self.chart(1, 0, "Diagram Pareto nilai pemakaian", "Batang: nilai penjualan  •  Garis: persentase kumulatif",
                   span=2, height=300).render(draw)
        tree = self.table_card(2, "Peringkat barang", [
            ("no", "No", 40, "center"), ("kode", "Kode", 70, "center"), ("nama", "Barang", 260, "w"),
            ("qty", "Unit terjual", 90, "e"), ("nilai", "Nilai", 110, "e"), ("persen", "% nilai", 80, "e"),
            ("kum", "% kumulatif", 90, "e"), ("kelas", "Kelas", 70, "center")], height=min(12, len(rows) + 1))
        for i, r in enumerate(rows, start=1):
            tree.insert("", "end", tags=(f"kelas{r['kelas']}",), values=(
                i, r["kode"], r["nama"], num(r["qty"]), rp(r["nilai"]), pct(r["persen"], 1), pct(r["kum"], 1), r["kelas"]))
        zebra(tree)
        self.note(3, "Analisis ABC mengurutkan barang berdasarkan nilai permintaan (jumlah terjual x harga per unit). "
                     "Kelas A mewakili sekitar 80% nilai pemakaian dan perlu pengawasan stok paling ketat; kelas B "
                     "sekitar 15% berikutnya; kelas C sisanya sehingga cukup dikontrol secara longgar. Permintaan "
                     "dihitung dari transaksi keluar berketerangan Penjualan dan Sampel/promosi.")
        self.export_data = (["No", "Kode", "Barang", "Unit Terjual", "Nilai", "% Nilai", "% Kumulatif", "Kelas"],
                            [[i, r["kode"], r["nama"], r["qty"], r["nilai"], round(r["persen"], 2), round(r["kum"], 2),
                              r["kelas"]] for i, r in enumerate(rows, start=1)])

    # ---------- pesan ulang ----------
    def tab_reorder(self):
        rows = self.store.reorder_table()
        s = self.store.settings
        counts = {"Kritis": 0, "Perlu pesan": 0, "Aman": 0}
        for r in rows:
            counts[r["status"]] += 1
        cards = self.kpi_row(0, [("🚨", "Kritis", T.DANGER, T.DANGER_SOFT), ("🛒", "Perlu dipesan", T.WARN, T.WARN_SOFT),
                                 ("✅", "Aman", T.SUCCESS, T.SUCCESS_SOFT), ("📦", "Total saran pesan", T.INFO, T.INFO_SOFT)])
        cards[0].set(str(counts["Kritis"]), "stok ≤ minimum", T.DANGER if counts["Kritis"] else T.MUTED)
        cards[1].set(str(counts["Perlu pesan"]), "stok ≤ titik pesan ulang")
        cards[2].set(str(counts["Aman"]), "stok di atas titik pesan ulang", T.SUCCESS)
        total_saran = sum(r["saran"] for r in rows)
        cards[3].set(f"{num(total_saran)} unit", f"lead time {s['lead_time']} hari  •  cakupan {s['target_cover']} hari")

        def draw(fig):
            ax = fig.add_subplot(111)
            style_axes(ax)
            items = [r for r in rows][:14][::-1]
            if not items:
                note_axes(ax, "Belum ada barang")
                return
            y = list(range(len(items)))
            colors = [{"Kritis": T.DANGER, "Perlu pesan": T.WARN, "Aman": T.SUCCESS}[r["status"]] for r in items]
            ax.barh(y, [r["stok"] for r in items], color=colors, height=0.55, zorder=2)
            ax.scatter([r["rop"] for r in items], y, marker="D", s=40, color="#0F3D20", zorder=3, label="Titik pesan ulang")
            ax.scatter([r["target"] for r in items], y, marker="|", s=240, color=T.INFO, zorder=3, linewidths=2,
                       label="Target stok")
            ax.set_yticks(y)
            ax.set_yticklabels([trunc(r["nama"], 26) for r in items], fontsize=8, color=T.TEXT)
            ax.grid(axis="x", color="#E4F0E7", zorder=0)
            ax.legend(loc="lower right", fontsize=8, frameon=False)

        self.chart(1, 0, "Stok terhadap titik pesan ulang", "Warna batang = status  •  Berlian = ROP  •  Garis biru = target",
                   span=2, height=300).render(draw)
        tree = self.table_card(2, "Rekomendasi pemesanan ulang", [
            ("kode", "Kode", 60, "center"), ("nama", "Barang", 220, "w"), ("stok", "Stok", 60, "e"),
            ("min", "Min", 50, "e"), ("avg", "Rata² keluar/hari", 110, "e"), ("cover", "Cukup (hari)", 90, "e"),
            ("rop", "ROP", 55, "e"), ("target", "Target", 65, "e"), ("status", "Status", 90, "center"),
            ("saran", "Saran jumlah", 95, "e"), ("sup", "Sumber", 150, "w")], height=min(12, len(rows) + 1))
        for r in rows:
            tag = {"Kritis": "kritis", "Perlu pesan": "pesan"}.get(r["status"], "")
            tree.insert("", "end", tags=(tag,) if tag else (), values=(
                r["kode"], r["nama"], num(r["stok"]), num(r["minimum"]), dec(r["avg"], 1),
                "-" if r["cover"] is None else dec(r["cover"], 1), num(r["rop"]), num(r["target"]), r["status"],
                num(r["saran"]) if r["saran"] else "-", r["supplier"]))
        zebra(tree)
        act = tk.Frame(self.scroll.inner, bg=T.BG)
        act.grid(row=3, column=0, columnspan=2, sticky="ew", padx=px(22), pady=(0, px(8)))
        RoundButton(act, "Buat pesanan dari saran", self.make_order, bg=T.SUCCESS, padx=16, pady=8).pack(side="left")
        self.note(4, f"Titik pesan ulang (ROP) = rata-rata permintaan harian x lead time ({s['lead_time']} hari) + stok minimum. "
                     f"Target stok = rata-rata harian x (lead time + cakupan {s['target_cover']} hari) + stok minimum. "
                     f"Saran jumlah = target - stok saat ini, hanya untuk barang berstatus Kritis atau Perlu pesan. "
                     f"Rata-rata harian dihitung dari {s['window_analisis']} hari terakhir (maksimal selama observasi berjalan). "
                     "Ubah lead time dan cakupan di menu Pengaturan > Operasional.")
        self.export_data = (["Kode", "Barang", "Stok", "Minimum", "Rata-rata Keluar/Hari", "Cukup (hari)", "ROP", "Target",
                             "Status", "Saran Jumlah", "Sumber"],
                            [[r["kode"], r["nama"], r["stok"], r["minimum"], round(r["avg"], 2),
                              "" if r["cover"] is None else round(r["cover"], 1), r["rop"], r["target"], r["status"],
                              r["saran"], r["supplier"]] for r in rows])

    def make_order(self):
        items = [{"kode": r["kode"], "qty": r["saran"], "diterima": 0} for r in self.store.reorder_table() if r["saran"] > 0]
        if not items:
            Toast.show(self, "Semua stok aman, tidak ada saran pesanan", "info")
            return
        OrderDialog(self, self.app, None, lambda: (self.app.update_alerts(), self.app.go("pesanan")), prefill=items)

    # ---------- perputaran ----------
    def tab_turnover(self):
        start, end = self.period_range()
        rows = self.store.turnover_table(start, end)
        total_keluar = sum(r["keluar"] for r in rows)
        avg_stok = sum(r["avg_stok"] for r in rows)
        turn_all = safe_div(total_keluar, avg_stok)
        days = max(1, (end - start).days + 1)
        cards = self.kpi_row(0, [("🔄", "Perputaran total", T.PRIMARY, T.PRIMARY_SOFT),
                                 ("⏱️", "Hari persediaan (DOI)", T.INFO, T.INFO_SOFT),
                                 ("📤", "Total unit keluar", T.WARN, T.WARN_SOFT),
                                 ("📦", "Rata-rata stok", T.SUCCESS, T.SUCCESS_SOFT)])
        cards[0].set(f"{dec(turn_all, 2)}x", f"dalam {days} hari")
        cards[1].set("-" if not turn_all else f"{dec(days / turn_all, 1)} hari", "lama stok bertahan sebelum habis")
        cards[2].set(num(total_keluar), "semua jenis keluar")
        cards[3].set(num(avg_stok), "(stok awal + akhir) / 2")

        def draw(fig):
            ax = fig.add_subplot(111)
            style_axes(ax)
            items = sorted(rows, key=lambda r: r["turnover"])[-12:]
            if not items:
                note_axes(ax, "Belum ada data")
                return
            vals = [r["turnover"] for r in items]
            ax.barh([trunc(r["nama"], 26) for r in items], vals, color=T.ACCENT, height=0.6, zorder=2)
            ax.grid(axis="x", color="#E4F0E7", zorder=0)
            ax.tick_params(axis="y", labelsize=8, colors=T.TEXT)
            for i, v in enumerate(vals):
                ax.text(v + max(vals + [0.1]) * 0.01, i, f"{v:.2f}x", va="center", fontsize=8, fontweight="bold",
                        color=T.TEXT)
            ax.set_xlim(0, max(vals + [0.1]) * 1.15)

        self.chart(1, 0, "Perputaran persediaan per barang", "Semakin tinggi semakin cepat stok berputar",
                   span=2, height=300).render(draw)
        tree = self.table_card(2, "Rincian perputaran", [
            ("kode", "Kode", 60, "center"), ("nama", "Barang", 250, "w"), ("awal", "Stok awal", 80, "e"),
            ("akhir", "Stok akhir", 80, "e"), ("avg", "Rata² stok", 90, "e"), ("keluar", "Keluar", 70, "e"),
            ("turn", "Perputaran", 90, "e"), ("doi", "DOI (hari)", 90, "e")], height=min(12, len(rows) + 1))
        for r in rows:
            tree.insert("", "end", values=(r["kode"], r["nama"], num(r["awal"]), num(r["akhir"]), dec(r["avg_stok"], 1),
                                           num(r["keluar"]), f"{dec(r['turnover'], 2)}x",
                                           "-" if r["doi"] is None else dec(r["doi"], 1)))
        zebra(tree)
        self.note(3, "Perputaran = total unit keluar / rata-rata stok, dengan rata-rata stok = (stok awal periode + stok akhir "
                     "periode) / 2. DOI (days of inventory) = jumlah hari periode / perputaran, yaitu perkiraan lamanya "
                     "stok bertahan. Untuk barang kebutuhan harian, DOI yang sangat panjang menandakan stok berlebih atau "
                     "risiko mendekati kedaluwarsa.")
        self.export_data = (["Kode", "Barang", "Stok Awal", "Stok Akhir", "Rata-rata Stok", "Keluar", "Perputaran", "DOI (hari)"],
                            [[r["kode"], r["nama"], r["awal"], r["akhir"], round(r["avg_stok"], 2), r["keluar"],
                              round(r["turnover"], 3), "" if r["doi"] is None else round(r["doi"], 1)] for r in rows])

    # ---------- barang lambat ----------
    def tab_slow(self):
        days = int(self.store.settings.get("slow_days", 7))
        rows = self.store.slow_moving(days)
        value = sum(r["nilai"] for r in rows)
        active = len(self.store.sorted_products(active_only=True))
        cards = self.kpi_row(0, [("🐌", "Barang lambat", T.WARN, T.WARN_SOFT), ("💤", "Nilai tertahan", T.DANGER, T.DANGER_SOFT),
                                 ("📅", "Batas tanpa penjualan", T.INFO, T.INFO_SOFT)])
        cards[0].set(str(len(rows)), f"dari {active} barang aktif")
        cards[1].set(rp(value), "stok x harga per unit")
        cards[2].set(f"{days} hari", "ubah di Pengaturan > Operasional")
        tree = self.table_card(1, f"Barang tanpa penjualan ≥ {days} hari", [
            ("kode", "Kode", 70, "center"), ("nama", "Barang", 280, "w"), ("stok", "Stok", 80, "e"),
            ("terakhir", "Penjualan terakhir", 130, "center"), ("sejak", "Sejak (hari)", 100, "e"),
            ("nilai", "Nilai tertahan", 120, "e")], height=max(4, min(12, len(rows) + 1)))
        for r in rows:
            tree.insert("", "end", values=(r["kode"], r["nama"], num(r["stok"]),
                                           tgl_pendek(r["terakhir"]) if r["terakhir"] else "Belum pernah",
                                           "-" if r["since"] is None else r["since"], rp(r["nilai"])))
        zebra(tree)
        if not rows:
            tk.Label(self.scroll.inner, text="✅  Semua barang masih bergerak. Tidak ada barang lambat.",
                     font=F(11, "bold"), fg=T.SUCCESS, bg=T.BG).grid(row=2, column=0, columnspan=2, pady=px(10))
        self.note(3, "Barang lambat adalah barang yang masih memiliki stok tetapi tidak terjual selama batas hari tertentu. "
                     "Pertimbangkan promosi, paket hemat, atau mengurangi pembelian berikutnya agar modal tidak tertahan "
                     "di gudang dan produk tidak mendekati kedaluwarsa.")
        self.export_data = (["Kode", "Barang", "Stok", "Penjualan Terakhir", "Sejak (hari)", "Nilai Tertahan"],
                            [[r["kode"], r["nama"], r["stok"], r["terakhir"].isoformat() if r["terakhir"] else "",
                              "" if r["since"] is None else r["since"], r["nilai"]] for r in rows])

    # ---------- peramalan ----------
    def tab_forecast(self):
        series_rows, out, ma = self.store.total_series_ma(28, 7)
        table = self.store.forecast_table(7, 7)
        avg_total = ma[-1] if ma else 0
        need_total = sum(r["need"] for r in table)
        gap_total = sum(r["gap"] for r in table)
        cards = self.kpi_row(0, [("📈", "Rata-rata keluar/hari", T.PRIMARY, T.PRIMARY_SOFT),
                                 ("🔮", "Perkiraan 7 hari ke depan", T.INFO, T.INFO_SOFT),
                                 ("⚠️", "Potensi kekurangan", T.DANGER, T.DANGER_SOFT)])
        cards[0].set(f"{dec(avg_total, 1)} unit", "rata-rata bergerak 7 hari")
        cards[1].set(f"{num(need_total)} unit", "kebutuhan seluruh barang")
        cards[2].set(f"{num(gap_total)} unit", "perlu ditambah dalam 7 hari",
                     T.DANGER if gap_total else T.SUCCESS)

        def draw(fig):
            ax = fig.add_subplot(111)
            style_axes(ax)
            n = len(series_rows)
            x = list(range(n))
            ax.bar(x, out, color=T.ACCENT, alpha=0.8, label="Keluar harian", zorder=2)
            ax.plot(x, ma, color=T.PRIMARY, linewidth=2, label="Rata-rata bergerak 7 hari", zorder=3)
            fx = list(range(n, n + 7))
            ax.plot([n - 1] + fx, [ma[-1] if ma else 0] + [avg_total] * 7, color=T.INFO, linestyle="--", linewidth=2,
                    label="Proyeksi 7 hari", zorder=3)
            labels = [f"{r[0].day} {BULAN_PENDEK[r[0].month - 1]}" for r in series_rows]
            future = ref_today()
            labels += [(future + dt.timedelta(days=i + 1)).strftime("%d/%m") for i in range(7)]
            ticks = list(range(0, n + 7, 3))
            ax.set_xticks(ticks)
            ax.set_xticklabels([labels[i] for i in ticks], fontsize=7, rotation=45)
            ax.grid(axis="y", color="#E4F0E7", zorder=0)
            ax.legend(loc="upper left", fontsize=8, frameon=False, ncol=3)

        self.chart(1, 0, "Total barang keluar harian & proyeksi", "28 hari terakhir dan perkiraan 7 hari ke depan",
                   span=2, height=300).render(draw)
        tree = self.table_card(2, "Perkiraan kebutuhan per barang (7 hari)", [
            ("kode", "Kode", 60, "center"), ("nama", "Barang", 250, "w"), ("avg", "Rata² keluar/hari", 110, "e"),
            ("need", "Kebutuhan 7 hari", 110, "e"), ("stok", "Stok kini", 80, "e"), ("gap", "Kekurangan", 90, "e"),
            ("habis", "Habis dalam (hari)", 120, "e")], height=min(12, len(table) + 1))
        for r in table:
            tree.insert("", "end", tags=("kritis",) if r["gap"] else (), values=(
                r["kode"], r["nama"], dec(r["avg"], 1), num(r["need"]), num(r["stok"]), num(r["gap"]) if r["gap"] else "-",
                "-" if r["habis_hari"] is None else dec(r["habis_hari"], 1)))
        zebra(tree)
        self.note(3, "Peramalan memakai metode rata-rata bergerak sederhana: kebutuhan 7 hari = rata-rata keluar harian "
                     "(7 hari terakhir) x 7. Metode ini cocok untuk permintaan stabil dan jangka pendek; akurasinya "
                     "turun bila ada lonjakan musiman, promosi, atau hari libur. Gunakan sebagai pembanding bersama "
                     "penilaian pemilik usaha.")
        self.export_data = (["Kode", "Barang", "Rata-rata Keluar/Hari", "Kebutuhan 7 Hari", "Stok", "Kekurangan",
                             "Habis dalam (hari)"],
                            [[r["kode"], r["nama"], round(r["avg"], 2), r["need"], r["stok"], r["gap"],
                              "" if r["habis_hari"] is None else round(r["habis_hari"], 1)] for r in table])

    def export(self):
        headers, rows = self.export_data
        if not rows:
            Toast.show(self, "Tidak ada data untuk diekspor", "warn")
            return
        name = "analisis_" + self.tab_var.get().lower().replace(" ", "_") + ".csv"
        if export_csv(self, name, headers, rows):
            Toast.show(self, "Analisis diekspor", "success")

    def on_show(self):
        self.render_tab()


# ==============================================================================
#  HALAMAN LAPORAN
# ==============================================================================
class LaporanPage(tk.Frame):
    title = "Laporan persediaan"
    subtitle = "Rekap stok awal, masuk, keluar, dan saldo akhir per periode"

    def __init__(self, master, app):
        super().__init__(master, bg=T.BG)
        self.app, self.store = app, app.store
        self.preset_var = tk.StringVar(value="Observasi")
        self._busy = False
        self.start = self.end = None
        self.scroll = ScrollFrame(self, bg=T.BG)
        self.scroll.pack(fill="both", expand=True)
        body = self.scroll.inner
        pad = px(22)
        body.columnconfigure(0, weight=3, uniform="lap")
        body.columnconfigure(1, weight=2, uniform="lap")

        bar, row = toolbar(body)
        bar.grid(row=0, column=0, columnspan=2, sticky="ew", padx=pad, pady=(px(18), px(8)))
        Segmented(row, ["Hari Ini", "7 Hari", "30 Hari", "Bulan Ini", "Observasi", "Semua"], self.preset_var,
                  command=self.apply_preset, padx=10, pady=4).pack(side="left")
        RoundButton(row, "Ekspor HTML", self.export_html, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=12, pady=6).pack(side="right")
        RoundButton(row, "Format formulir", self.export_form, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=12,
                    pady=6).pack(side="right", padx=px(8))
        RoundButton(row, "Ekspor CSV", self.export_csv, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=12, pady=6).pack(side="right")
        RoundButton(row, "Ringkasan teks", self.show_text, bg=T.ACCENT, padx=12, pady=6).pack(side="right", padx=px(8))
        row2 = tk.Frame(bar, bg=T.CARD)
        row2.pack(fill="x", padx=px(16), pady=(0, px(12)))
        tk.Label(row2, text="Dari", font=F(9), fg=T.MUTED, bg=T.CARD).pack(side="left")
        self.from_field = DateField(row2, self.store, bg=T.CARD, width=11, on_change=self.on_dates,
                                    show_hint=False, allow_future=True)
        self.from_field.pack(side="left", padx=(px(6), px(10)))
        tk.Label(row2, text="sampai", font=F(9), fg=T.MUTED, bg=T.CARD).pack(side="left")
        self.to_field = DateField(row2, self.store, bg=T.CARD, width=11, on_change=self.on_dates,
                                  show_hint=False, allow_future=True)
        self.to_field.pack(side="left", padx=(px(6), 0))
        muted_label(row2, "Kosongkan tanggal untuk tanpa batas  •  format TTTT-BB-HH", size=8).pack(side="left", padx=px(14))

        grid, self.kpis = kpi_grid(body, [
            ("🧾", "Transaksi", T.INFO, T.INFO_SOFT), ("📥", "Total masuk", T.SUCCESS, T.SUCCESS_SOFT),
            ("📤", "Total keluar", T.PRIMARY, T.PRIMARY_SOFT), ("📦", "Stok akhir total", T.VIOLET, T.VIOLET_SOFT),
            ("💵", "Nilai barang keluar", T.PRIMARY, T.PRIMARY_SOFT), ("🧺", "Nilai barang masuk", T.SUCCESS, T.SUCCESS_SOFT),
            ("📈", "Perkiraan laba kotor", T.SUCCESS, T.SUCCESS_SOFT), ("💰", "Nilai persediaan akhir", T.WARN, T.WARN_SOFT)])
        grid.grid(row=1, column=0, columnspan=2, sticky="ew", padx=pad, pady=px(4))

        self.ch_day = ChartCard(body, "Masuk & keluar per hari", "Unit pada periode laporan", height=240)
        self.ch_day.grid(row=2, column=0, sticky="nsew", padx=(pad, px(8)), pady=px(8))
        self.ch_reason = ChartCard(body, "Komposisi barang keluar", "Berdasarkan keterangan", height=240)
        self.ch_reason.grid(row=2, column=1, sticky="nsew", padx=(px(8), pad), pady=px(8))

        left = card_frame(body)
        left.grid(row=3, column=0, columnspan=2, sticky="nsew", padx=pad, pady=px(8))
        section_title(left, "Rekap per barang", size=11).pack(anchor="w", padx=px(16), pady=(px(14), px(2)))
        muted_label(left, "Stok akhir = stok awal periode + masuk - keluar").pack(anchor="w", padx=px(16), pady=(0, px(6)))
        wrap, self.tree_prod = make_tree(left, [
            ("kode", "Kode", 60, "center"), ("nama", "Barang", 230, "w"), ("sat", "Satuan", 65, "center"),
            ("awal", "Stok awal", 75, "e"), ("masuk", "Masuk", 65, "e"), ("keluar", "Keluar", 65, "e"),
            ("akhir", "Stok akhir", 80, "e"), ("min", "Min", 55, "e"), ("harga", "Harga/unit", 90, "e"),
            ("nilai", "Nilai akhir", 100, "e"), ("status", "Status", 80, "center")], height=11)
        wrap.pack(fill="x", padx=px(12), pady=(0, px(14)))

        day_card = card_frame(body)
        day_card.grid(row=4, column=0, sticky="nsew", padx=(pad, px(8)), pady=px(8))
        section_title(day_card, "Rekap per hari", size=11).pack(anchor="w", padx=px(16), pady=(px(14), px(6)))
        wrap, self.tree_day = make_tree(day_card, [
            ("tgl", "Tanggal", 90, "center"), ("hari", "Hari ke-", 60, "center"), ("trx", "Trx", 45, "e"),
            ("masuk", "Masuk", 65, "e"), ("keluar", "Keluar", 65, "e"), ("net", "Net", 60, "e"),
            ("nilai", "Nilai keluar", 100, "e")], height=8)
        wrap.pack(fill="x", padx=px(12), pady=(0, px(14)))

        right = tk.Frame(body, bg=T.BG)
        right.grid(row=4, column=1, sticky="nsew", padx=(px(8), pad), pady=px(8))
        right.columnconfigure(0, weight=1)
        reason_card = card_frame(right)
        reason_card.grid(row=0, column=0, sticky="nsew")
        section_title(reason_card, "Rekap per keterangan", size=11).pack(anchor="w", padx=px(16), pady=(px(14), px(6)))
        wrap, self.tree_reason = make_tree(reason_card, [
            ("jenis", "Jenis", 65, "center"), ("alasan", "Keterangan", 130, "w"), ("trx", "Trx", 45, "e"),
            ("unit", "Unit", 65, "e"), ("nilai", "Nilai", 95, "e")], height=5)
        wrap.pack(fill="x", padx=px(12), pady=(0, px(14)))
        sup_card = card_frame(right)
        sup_card.grid(row=1, column=0, sticky="nsew", pady=(px(10), 0))
        section_title(sup_card, "Rekap barang masuk per sumber", size=11).pack(anchor="w", padx=px(16), pady=(px(14), px(6)))
        wrap, self.tree_sup = make_tree(sup_card, [
            ("sup", "Sumber", 170, "w"), ("trx", "Trx", 45, "e"), ("unit", "Unit", 65, "e"), ("nilai", "Nilai", 95, "e")],
            height=4)
        wrap.pack(fill="x", padx=px(12), pady=(0, px(14)))
        tk.Frame(body, bg=T.BG, height=px(14)).grid(row=5, column=0)
        self.data = {}

    # ---------- periode ----------
    def apply_preset(self):
        today = ref_today()
        p = self.preset_var.get()
        if p == "Hari Ini":
            start, end = today, today
        elif p == "7 Hari":
            start, end = today - dt.timedelta(days=6), today
        elif p == "30 Hari":
            start, end = today - dt.timedelta(days=29), today
        elif p == "Bulan Ini":
            start, end = today.replace(day=1), today
        elif p == "Observasi":
            start, end = self.store.observation_start(), today
        else:
            start, end = None, None
        self._busy = True
        self.from_field.set_date(start)
        self.to_field.set_date(end)
        self._busy = False
        self.refresh()

    def on_dates(self):
        if not self._busy and hasattr(self, "tree_prod"):
            self.refresh()

    def period_text(self):
        a = self.start.isoformat() if self.start else "awal"
        b = self.end.isoformat() if self.end else "sekarang"
        return f"{a} s.d. {b}"

    # ---------- hitung & tampilkan ----------
    def refresh(self):
        st = self.store
        self.start, self.end = self.from_field.get_date(), self.to_field.get_date()
        if self.start and self.end and self.start > self.end:
            Toast.show(self, "Tanggal awal melewati tanggal akhir", "error")
            return
        trxs = st.trx_in_range(self.start, self.end)
        s = st.summarize(trxs)
        mv = st.movement(self.start, self.end)
        prods = st.sorted_products(active_only=True)
        akhir_total = sum(mv[p["kode"]]["akhir"] for p in prods)
        nilai_akhir = sum(mv[p["kode"]]["akhir"] * p["harga"] for p in prods)
        laba = 0
        has_hpp = any(int(p.get("hpp", 0) or 0) > 0 for p in st.products.values())
        for t in trxs:
            if t["jenis"] == "Keluar" and t["alasan"] == "Penjualan":
                p = st.products.get(t["kode"])
                laba += t["jumlah"] * (t["harga"] - (p["hpp"] if p else 0))
        self.kpis[0].set(str(s["count"]), f"{s['masuk_trx']} masuk  •  {s['keluar_trx']} keluar")
        self.kpis[1].set(f"{num(s['masuk_qty'])} unit", "barang masuk periode ini", T.SUCCESS)
        self.kpis[2].set(f"{num(s['keluar_qty'])} unit", "barang keluar periode ini", T.PRIMARY)
        self.kpis[3].set(num(akhir_total), f"net periode {s['net_qty']:+d} unit")
        self.kpis[4].set(rp(s["keluar_nilai"]), "jumlah x harga per unit")
        self.kpis[5].set(rp(s["masuk_nilai"]), "jumlah x harga per unit")
        self.kpis[6].set(rp(laba) if has_hpp else "n/a", "penjualan x (harga - HPP)" if has_hpp else "HPP belum diisi (tidak ada di Excel)", T.SUCCESS)
        self.kpis[7].set(rp(nilai_akhir), "stok akhir x harga per unit")

        self.tree_prod.delete(*self.tree_prod.get_children())
        for p in prods:
            m = mv[p["kode"]]
            status = stock_status(m["akhir"], p["stok_min"])
            tag = {"Habis": "habis", "Menipis": "tipis", "Waspada": "waspada"}.get(status)
            self.tree_prod.insert("", "end", tags=(tag,) if tag else (), values=(
                p["kode"], p["nama"], p["satuan"], num(m["awal"]), num(m["masuk"]), num(m["keluar"]), num(m["akhir"]),
                num(p["stok_min"]), rp(p["harga"]), rp(m["akhir"] * p["harga"]), status))
        self.tree_prod.insert("", "end", tags=("total",), values=(
            "", "TOTAL", "", num(sum(mv[p["kode"]]["awal"] for p in prods)), num(s["masuk_qty"]), num(s["keluar_qty"]),
            num(akhir_total), "", "", rp(nilai_akhir), ""))
        zebra(self.tree_prod)

        by_day = defaultdict(lambda: [0, 0, 0, 0])
        for t in trxs:
            r = by_day[t["tanggal"]]
            r[0] += 1
            if t["jenis"] == "Masuk":
                r[1] += t["jumlah"]
            else:
                r[2] += t["jumlah"]
                r[3] += t["jumlah"] * t["harga"]
        self.tree_day.delete(*self.tree_day.get_children())
        for d in sorted(by_day, reverse=True):
            r = by_day[d]
            self.tree_day.insert("", "end", values=(d, st.observation_day(d), r[0], num(r[1]), num(r[2]),
                                                    f"{r[1] - r[2]:+d}", rp(r[3])))
        zebra(self.tree_day)

        reasons = Store.reason_totals(trxs)
        self.tree_reason.delete(*self.tree_reason.get_children())
        for (jenis, alasan), (c, q, v) in sorted(reasons.items(), key=lambda kv: (kv[0][0], -kv[1][1])):
            self.tree_reason.insert("", "end", tags=("masuk" if jenis == "Masuk" else "keluar",),
                                    values=(jenis, alasan, c, num(q), rp(v)))
        zebra(self.tree_reason)
        sup = Store.supplier_totals(trxs)
        self.tree_sup.delete(*self.tree_sup.get_children())
        for name, (c, q, v) in sorted(sup.items(), key=lambda kv: -kv[1][1]):
            self.tree_sup.insert("", "end", values=(name, c, num(q), rp(v)))
        zebra(self.tree_sup)
        self.data = {"summary": s, "mv": mv, "laba": laba, "has_hpp": has_hpp, "nilai_akhir": nilai_akhir, "reasons": reasons,
                     "by_day": by_day, "trxs": trxs, "sup": sup}
        self.ch_day.render(self.draw_day)
        self.ch_reason.render(self.draw_reason)

    def draw_day(self, fig):
        ax = fig.add_subplot(111)
        style_axes(ax)
        start = self.start or self.store.observation_start()
        end = self.end or ref_today()
        if (end - start).days > 120:
            start = end - dt.timedelta(days=120)
        rows = self.store.range_series(start, end)
        if not any(r[1] or r[2] for r in rows):
            note_axes(ax, "Belum ada transaksi pada periode ini")
            return
        x = list(range(len(rows)))
        w = 0.4 if len(rows) <= 31 else 0.8
        ax.bar([i - w / 2 for i in x], [r[1] for r in rows], width=w, color=T.SUCCESS, label="Masuk", zorder=2)
        ax.bar([i + w / 2 for i in x], [r[2] for r in rows], width=w, color=T.PRIMARY, label="Keluar", zorder=2)
        step = 1 if len(rows) <= 14 else (2 if len(rows) <= 31 else 7)
        ax.set_xticks(x[::step])
        ax.set_xticklabels([f"{r[0].day} {BULAN_PENDEK[r[0].month - 1]}" for r in rows][::step], fontsize=7,
                           rotation=0 if len(rows) <= 10 else 45)
        ax.grid(axis="y", color="#E4F0E7", zorder=0)
        ax.legend(loc="upper left", fontsize=8, frameon=False, ncol=2)

    def draw_reason(self, fig):
        ax = fig.add_subplot(111)
        reasons = {k[1]: v[1] for k, v in self.data.get("reasons", {}).items() if k[0] == "Keluar"}
        if not reasons:
            note_axes(ax, "Belum ada barang keluar")
            return
        names = list(reasons)
        wedges, _t, autos = ax.pie([reasons[n] for n in names], colors=CHART_COLORS[:len(names)], startangle=90,
                                   counterclock=False, autopct=lambda p: f"{p:.0f}%" if p >= 6 else "",
                                   pctdistance=0.78, wedgeprops=dict(width=0.42, edgecolor="white", linewidth=2))
        for a in autos:
            a.set_color("white")
            a.set_fontsize(8)
            a.set_fontweight("bold")
        ax.legend(wedges, names, loc="center left", bbox_to_anchor=(1.0, 0.5), fontsize=8, frameon=False)
        ax.set_aspect("equal")

    # ---------- ekspor ----------
    def report_rows(self):
        st, mv = self.store, self.data["mv"]
        rows = []
        for p in st.sorted_products(active_only=True):
            m = mv[p["kode"]]
            rows.append([p["kode"], p["nama"], p["kategori"], p["satuan"], m["awal"], m["masuk"], m["keluar"], m["akhir"],
                         p["stok_min"], p["harga"], m["akhir"] * p["harga"], stock_status(m["akhir"], p["stok_min"])])
        return rows

    def export_csv(self):
        rows = self.report_rows()
        if not rows:
            Toast.show(self, "Tidak ada data pada periode ini", "warn")
            return
        path = export_csv(self, "laporan_persediaan.csv",
                          ["Kode Barang", "Nama Barang/Produk", "Kategori", "Satuan", "Stok Awal Periode", "Total Masuk",
                           "Total Keluar", "Stok Akhir", "Stok Minimum", "Harga per Unit", "Nilai Akhir", "Status"], rows)
        if path:
            Toast.show(self, "Laporan diekspor", "success")

    def export_form(self):
        rows = self.store.export_observasi_rows(self.start, self.end)
        if not rows:
            Toast.show(self, "Tidak ada data untuk diekspor", "warn")
            return
        if export_csv(self, "formulir_observasi_inventory.csv", Store.OBSERVASI_HEADERS, rows):
            Toast.show(self, "Diekspor sesuai format formulir observasi", "success")

    def summary_text(self):
        st, d = self.store, self.data
        s = d["summary"]
        w = 76
        lines = [st.settings["nama_usaha"].upper().center(w), "LAPORAN PERSEDIAAN".center(w), "=" * w,
                 f"Periode   : {self.period_text()}", f"Dicetak   : {now_str()} oleh {self.app.user}", "-" * w,
                 f"Transaksi              : {s['count']} ({s['masuk_trx']} masuk, {s['keluar_trx']} keluar)",
                 f"Total barang masuk     : {num(s['masuk_qty'])} unit  ({rp(s['masuk_nilai'])})",
                 f"Total barang keluar    : {num(s['keluar_qty'])} unit  ({rp(s['keluar_nilai'])})",
                 f"Perkiraan laba kotor   : {laba_text(d)}", f"Nilai persediaan akhir : {rp(d['nilai_akhir'])}", "-" * w,
                 f"{'Kode':<7}{'Barang':<30}{'Awal':>7}{'Masuk':>7}{'Keluar':>7}{'Akhir':>7}  Status", "-" * w]
        for r in self.report_rows():
            lines.append(f"{r[0]:<7}{trunc(r[1], 29):<30}{num(r[4]):>7}{num(r[5]):>7}{num(r[6]):>7}{num(r[7]):>7}  {r[11]}")
        lines += ["-" * w, "Barang keluar per keterangan:"]
        for (jenis, alasan), (c, q, v) in sorted(d["reasons"].items()):
            if jenis == "Keluar":
                lines.append(f"  {alasan:<24}{num(q):>8} unit  {rp(v):>16}")
        low = st.low_stock()
        if low:
            lines += ["-" * w, "Barang di bawah stok minimum:"]
            for p in low:
                lines.append(f"  {p['kode']} {trunc(p['nama'], 34):<35} stok {num(st.stock_of(p['kode']))} (min {num(p['stok_min'])})")
        lines.append("=" * w)
        return "\n".join(lines)

    def show_text(self):
        TextViewer(self, "Ringkasan laporan", self.summary_text(), "ringkasan_laporan.txt", self.period_text(),
                   width=780, height=700)

    def export_html(self):
        import html as _html
        import webbrowser
        st, d = self.store, self.data
        s = d["summary"]
        esc = _html.escape
        rows_html = "".join(
            "<tr>" + "".join(f"<td>{esc(str(c))}</td>" for c in (r[0], r[1], r[3], num(r[4]), num(r[5]), num(r[6]),
                                                                  num(r[7]), num(r[8]), rp(r[9]), rp(r[10]), r[11])) + "</tr>"
            for r in self.report_rows())
        doc = f"""<!DOCTYPE html><html lang="id"><head><meta charset="utf-8"><title>Laporan Persediaan</title>
<style>body{{font-family:Segoe UI,Arial,sans-serif;margin:32px;color:#12301D}}h1{{color:#0B9A4A;margin-bottom:0}}
.k{{display:flex;gap:12px;flex-wrap:wrap;margin:18px 0}}.k div{{background:#E8F5EB;border-radius:10px;padding:12px 18px}}
.k b{{display:block;font-size:20px}}table{{border-collapse:collapse;width:100%}}th{{background:#0B9A4A;color:#fff;text-align:left}}
th,td{{padding:7px 10px;border-bottom:1px solid #DDEBE0;font-size:13px}}tr:nth-child(even){{background:#F7FBF8}}</style></head><body>
<h1>{esc(st.settings['nama_usaha'])}</h1><p>Laporan persediaan &middot; {esc(self.period_text())} &middot; dicetak {esc(now_str())}</p>
<div class="k"><div>Transaksi<b>{s['count']}</b></div><div>Barang masuk<b>{num(s['masuk_qty'])} unit</b></div>
<div>Barang keluar<b>{num(s['keluar_qty'])} unit</b></div><div>Laba kotor (perkiraan)<b>{laba_text(d)}</b></div>
<div>Nilai persediaan<b>{rp(d['nilai_akhir'])}</b></div></div>
<table><tr><th>Kode</th><th>Barang</th><th>Satuan</th><th>Stok awal</th><th>Masuk</th><th>Keluar</th><th>Stok akhir</th>
<th>Min</th><th>Harga/unit</th><th>Nilai akhir</th><th>Status</th></tr>{rows_html}</table></body></html>"""
        path = filedialog.asksaveasfilename(parent=self, defaultextension=".html", initialfile="laporan_persediaan.html",
                                            filetypes=[("Halaman web", "*.html")])
        if not path:
            return
        try:
            with open(path, "w", encoding="utf-8") as fh:
                fh.write(doc)
        except OSError as exc:
            messagebox.showerror("Gagal menyimpan", str(exc), parent=self)
            return
        Toast.show(self, "Laporan HTML disimpan", "success")
        try:
            webbrowser.open("file://" + os.path.abspath(path))
        except Exception:
            pass

    def on_show(self):
        self.apply_preset()
        self.scroll.scroll_top()


# ==============================================================================
#  HALAMAN LOG AKTIVITAS
# ==============================================================================
class LogPage(tk.Frame):
    title = "Log aktivitas"
    subtitle = "Jejak audit: siapa mengubah apa dan kapan"

    def __init__(self, master, app):
        super().__init__(master, bg=T.BG)
        self.app, self.store = app, app.store
        self.search_var = tk.StringVar()
        self.user_var = tk.StringVar(value="Semua pengguna")
        self.period_var = tk.StringVar(value="7 Hari")
        pad = px(22)
        bar, row = toolbar(self)
        bar.pack(fill="x", padx=pad, pady=(px(18), px(8)))
        tk.Label(row, text="🔍", font=FE(11), bg=T.CARD).pack(side="left")
        self.search_entry = styled_entry(row, self.search_var, width=26)
        self.search_entry.pack(side="left", ipady=px(5), padx=(px(6), px(12)))
        self.user_combo = styled_combo(row, ["Semua pengguna"], self.user_var, 18)
        self.user_combo.pack(side="left", ipady=px(2))
        Segmented(row, ["Hari Ini", "7 Hari", "30 Hari", "Semua"], self.period_var, command=self.refresh,
                  padx=10, pady=4).pack(side="left", padx=px(12))
        RoundButton(row, "Ekspor CSV", self.export, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=14, pady=7).pack(side="right")
        RoundButton(row, "Hapus log", self.clear_log, bg=T.DANGER_SOFT, fg=T.DANGER, padx=14, pady=7).pack(
            side="right", padx=px(8))
        for var in (self.search_var, self.user_var):
            var.trace_add("write", lambda *a: self.refresh())
        table = card_frame(self)
        table.pack(fill="both", expand=True, padx=pad, pady=(0, px(10)))
        wrap, self.tree = make_tree(table, [
            ("waktu", "Waktu", 150, "center"), ("user", "Pengguna", 100, "center"), ("aksi", "Aksi", 170, "w"),
            ("detail", "Detail", 520, "w")], height=16)
        wrap.pack(fill="both", expand=True, padx=px(8), pady=px(8))
        self.tree.tag_configure("gagal", foreground=T.DANGER)
        foot = tk.Frame(self, bg=T.BG)
        foot.pack(fill="x", padx=pad, pady=(0, px(16)))
        self.summary = tk.Label(foot, text="", font=F(10, "bold"), fg=T.TEXT, bg=T.BG)
        self.summary.pack(side="left")

    def filtered(self):
        today = dt.date.today()
        p = self.period_var.get()
        start = {"Hari Ini": today, "7 Hari": today - dt.timedelta(days=6),
                 "30 Hari": today - dt.timedelta(days=29)}.get(p)
        q, user = self.search_var.get().strip().lower(), self.user_var.get()
        out = []
        for e in self.store.logs:
            if start and e["waktu"][:10] < start.isoformat():
                continue
            if user != "Semua pengguna" and e["user"] != user:
                continue
            if q and q not in e["aksi"].lower() and q not in e["detail"].lower():
                continue
            out.append(e)
        return list(reversed(out))

    def refresh(self):
        users = ["Semua pengguna"] + sorted({e["user"] for e in self.store.logs})
        self.user_combo.configure(values=users)
        rows = self.filtered()
        self.tree.delete(*self.tree.get_children())
        for e in rows[:1500]:
            self.tree.insert("", "end", tags=("gagal",) if "Gagal" in e["aksi"] else (),
                             values=(e["waktu"], e["user"], e["aksi"], e["detail"]))
        zebra(self.tree)
        shown = min(len(rows), 1500)
        self.summary.configure(text=f"{len(rows)} aktivitas" + (f" (menampilkan {shown} terbaru)" if shown < len(rows) else ""))

    def export(self):
        rows = [[e["waktu"], e["user"], e["aksi"], e["detail"]] for e in self.filtered()]
        if not rows:
            Toast.show(self, "Tidak ada log untuk diekspor", "warn")
            return
        if export_csv(self, "log_aktivitas.csv", ["Waktu", "Pengguna", "Aksi", "Detail"], rows):
            Toast.show(self, f"{len(rows)} log diekspor", "success")

    def clear_log(self):
        if not self.app.can("hapus_log"):
            Toast.show(self, "Hanya Admin yang boleh menghapus log", "error")
            return

        def do(_):
            self.store.logs = []
            self.store.log_event(self.app.user, "Hapus log", "Seluruh log dibersihkan")
            self.store.save()
            self.refresh()

        PromptDialog(self, "Hapus seluruh log", "Seluruh jejak aktivitas akan dihapus dan tidak bisa dikembalikan.",
                     do, ok_text="Hapus log", danger=True, expect="HAPUS", height=320)

    def focus_search(self):
        self.search_entry.focus_set()

    def export_page(self):
        self.export()

    def on_show(self):
        self.refresh()


# ==============================================================================
#  HALAMAN PENGATURAN
# ==============================================================================
class PengaturanPage(tk.Frame):
    title = "Pengaturan"
    subtitle = "Info usaha, parameter analisis, pengguna, keamanan, dan data"

    ADMIN_TABS = ["Info usaha", "Operasional", "Master", "Keamanan", "Pengguna", "Data & cadangan"]

    def __init__(self, master, app):
        super().__init__(master, bg=T.BG)
        self.app, self.store = app, app.store
        self.tab_var = tk.StringVar(value="Info usaha")
        self.holder = tk.Frame(self, bg=T.BG)
        self.holder.pack(fill="x", padx=px(22), pady=(px(18), px(4)))
        self.scroll = ScrollFrame(self, bg=T.BG)
        self.scroll.pack(fill="both", expand=True)
        self.v = {}

    # ---------- bantu ----------
    def tabs_for_role(self):
        return self.ADMIN_TABS if self.app.can("pengaturan") else ["Keamanan"]

    def build_tabs(self):
        for w in self.holder.winfo_children():
            w.destroy()
        tabs = self.tabs_for_role()
        if self.tab_var.get() not in tabs:
            self.tab_var.set(tabs[0])
        Segmented(self.holder, tabs, self.tab_var, command=self.render_tab, padx=14, pady=6,
                  font=F(10, "bold")).pack(anchor="w")

    def clear(self):
        for w in self.scroll.inner.winfo_children():
            w.destroy()

    def card(self, title, sub):
        c = card_frame(self.scroll.inner)
        c.pack(fill="x", padx=px(22), pady=(px(10), px(8)))
        section_title(c, title, size=12).pack(anchor="w", padx=px(18), pady=(px(16), 0))
        muted_label(c, sub).pack(anchor="w", padx=px(18), pady=(0, px(8)))
        return c

    def form_row(self, parent, label, var, show="", width=34, hint=""):
        row = tk.Frame(parent, bg=T.CARD)
        row.pack(fill="x", padx=px(18), pady=px(5))
        tk.Label(row, text=label, font=F(10), fg=T.TEXT, bg=T.CARD, width=28, anchor="w").pack(side="left")
        styled_entry(row, var, width=width, show=show).pack(side="left", ipady=px(5))
        if hint:
            muted_label(row, hint, size=8).pack(side="left", padx=px(10))
        return row

    def save_button(self, parent, text, cmd, bg=None):
        RoundButton(parent, text, cmd, bg=bg or T.PRIMARY).pack(anchor="e", padx=px(18), pady=(px(10), px(18)))

    def render_tab(self):
        self.clear()
        {"Info usaha": self.tab_info, "Operasional": self.tab_ops, "Master": self.tab_master,
         "Keamanan": self.tab_security, "Pengguna": self.tab_users, "Data & cadangan": self.tab_data}[self.tab_var.get()]()
        self.scroll.scroll_top()

    # ---------- info usaha ----------
    def tab_info(self):
        s = self.store.settings
        c = self.card("Info usaha", "Tampil pada laporan, struk teks, dan judul aplikasi")
        self.v = {k: tk.StringVar(value=s.get(k, "")) for k in ("nama_usaha", "pemilik", "alamat", "telepon")}
        self.form_row(c, "Nama usaha", self.v["nama_usaha"])
        self.form_row(c, "Nama pemilik / penanggung jawab", self.v["pemilik"])
        self.form_row(c, "Alamat", self.v["alamat"], width=50)
        self.form_row(c, "Telepon", self.v["telepon"])
        self.save_button(c, "Simpan info usaha", self.save_info)

    def save_info(self):
        if not self.v["nama_usaha"].get().strip():
            Toast.show(self, "Nama usaha wajib diisi", "error")
            return
        s = self.store.settings
        for k, var in self.v.items():
            s[k] = var.get().strip()
        self.store.log_event(self.app.user, "Ubah pengaturan", "Info usaha")
        self.store.save()
        self.app.update_branding()
        Toast.show(self, "Info usaha disimpan", "success")

    # ---------- operasional ----------
    def tab_ops(self):
        s = self.store.settings
        c = self.card("Periode observasi", "Tanggal ini menjadi 'Hari ke-1' pada seluruh laporan dan riwayat")
        row = tk.Frame(c, bg=T.CARD)
        row.pack(fill="x", padx=px(18), pady=px(5))
        tk.Label(row, text="Tanggal mulai observasi", font=F(10), fg=T.TEXT, bg=T.CARD, width=28, anchor="w").pack(side="left")
        self.start_field = DateField(row, None, value=self.store.observation_start(), bg=T.CARD, allow_future=True)
        self.start_field.pack(side="left")
        muted_label(c, "Stok awal pada data barang dianggap jumlah stok pada tanggal ini.", size=8).pack(
            anchor="w", padx=px(18), pady=(px(2), 0))
        c2 = self.card("Parameter analisis & pesan ulang", "Dipakai oleh halaman Analisis dan saran pesanan")
        self.v = {"lead_time": tk.StringVar(value=str(s["lead_time"])),
                  "target_cover": tk.StringVar(value=str(s["target_cover"])),
                  "window_analisis": tk.StringVar(value=str(s["window_analisis"])),
                  "slow_days": tk.StringVar(value=str(s["slow_days"]))}
        self.form_row(c2, "Lead time produksi/pembelian", self.v["lead_time"], width=10, hint="hari")
        self.form_row(c2, "Target cakupan stok", self.v["target_cover"], width=10, hint="hari penjualan setelah lead time")
        self.form_row(c2, "Jendela rata-rata permintaan", self.v["window_analisis"], width=10, hint="hari terakhir")
        self.form_row(c2, "Batas barang lambat", self.v["slow_days"], width=10, hint="hari tanpa penjualan")
        self.save_button(c2, "Simpan pengaturan", self.save_ops)

    def save_ops(self):
        start = self.start_field.get_date()
        if not start:
            Toast.show(self, "Tanggal mulai observasi tidak valid", "error")
            return
        values = {}
        for key, var in self.v.items():
            n = parse_int(var.get())
            if n <= 0 or n > 365:
                Toast.show(self, "Parameter harus berupa angka 1 – 365", "error")
                return
            values[key] = n
        s = self.store.settings
        s["tanggal_mulai"] = start.isoformat()
        s.update(values)
        self.store.log_event(self.app.user, "Ubah pengaturan", "Periode observasi & parameter analisis")
        self.store.save()
        Toast.show(self, "Pengaturan disimpan", "success")

    # ---------- master kategori & satuan ----------
    def tab_master(self):
        wrap = tk.Frame(self.scroll.inner, bg=T.BG)
        wrap.pack(fill="x", padx=px(22), pady=px(10))
        wrap.columnconfigure(0, weight=1, uniform="m")
        wrap.columnconfigure(1, weight=1, uniform="m")
        self.list_editor(wrap, 0, "Kategori barang", "kategori", lambda v: any(p["kategori"] == v for p in self.store.products.values()))
        self.list_editor(wrap, 1, "Satuan", "satuan", lambda v: any(p["satuan"] == v for p in self.store.products.values()))

    def list_editor(self, parent, col, title, key, in_use):
        card = card_frame(parent)
        card.grid(row=0, column=col, sticky="nsew", padx=(0 if col == 0 else px(8), px(8) if col == 0 else 0))
        section_title(card, title, size=12).pack(anchor="w", padx=px(18), pady=(px(16), px(6)))
        lb = tk.Listbox(card, font=F(10), height=8, bd=0, highlightthickness=1, highlightbackground=T.BORDER,
                        selectbackground=T.PRIMARY_SOFT2, selectforeground=T.TEXT, activestyle="none")
        lb.pack(fill="x", padx=px(18))
        for item in self.store.settings[key]:
            lb.insert("end", item)
        var = tk.StringVar()
        row = tk.Frame(card, bg=T.CARD)
        row.pack(fill="x", padx=px(18), pady=(px(10), px(16)))
        ent = styled_entry(row, var, width=18)
        ent.pack(side="left", ipady=px(5))

        def add():
            v = var.get().strip()
            if not v:
                return
            if v in self.store.settings[key]:
                Toast.show(self, "Sudah ada dalam daftar", "warn")
                return
            self.store.settings[key].append(v)
            lb.insert("end", v)
            var.set("")
            self.store.save()

        def remove():
            sel = lb.curselection()
            if not sel:
                return
            v = lb.get(sel[0])
            if in_use(v):
                Toast.show(self, f"“{v}” masih dipakai oleh barang", "error")
                return
            self.store.settings[key].remove(v)
            lb.delete(sel[0])
            self.store.save()

        ent.bind("<Return>", lambda e: add())
        RoundButton(row, "Tambah", add, bg=T.ACCENT, padx=12, pady=6).pack(side="left", padx=px(6))
        RoundButton(row, "Hapus", remove, bg=T.DANGER_SOFT, fg=T.DANGER, padx=12, pady=6).pack(side="left")

    # ---------- keamanan ----------
    def tab_security(self):
        c = self.card("Ganti kata sandi", f"Akun yang sedang dipakai: {self.app.user} ({self.app.role})")
        self.old_pw, self.new_pw, self.new_pw2 = tk.StringVar(), tk.StringVar(), tk.StringVar()
        self.form_row(c, "Sandi lama", self.old_pw, show="•")
        self.form_row(c, "Sandi baru", self.new_pw, show="•", hint="minimal 6 karakter")
        self.form_row(c, "Ulangi sandi baru", self.new_pw2, show="•")
        self.save_button(c, "Ganti kata sandi", self.save_pw, bg=T.ACCENT)

    def save_pw(self):
        u = self.store.find_user(self.app.user)
        if not u or hash_pw(self.old_pw.get()) != u["password_hash"]:
            Toast.show(self, "Sandi lama tidak cocok", "error")
            return
        if self.new_pw.get() != self.new_pw2.get():
            Toast.show(self, "Konfirmasi sandi tidak sama", "error")
            return
        try:
            self.store.set_password(u["username"], self.new_pw.get(), self.app.user)
        except ValueError as exc:
            Toast.show(self, str(exc), "error")
            return
        for var in (self.old_pw, self.new_pw, self.new_pw2):
            var.set("")
        Toast.show(self, "Kata sandi berhasil diganti", "success")

    # ---------- pengguna ----------
    def tab_users(self):
        c = self.card("Pengguna aplikasi", "Admin: akses penuh  •  Staf: catat transaksi, lihat laporan, simpan draft opname")
        row = tk.Frame(c, bg=T.CARD)
        row.pack(fill="x", padx=px(18), pady=(0, px(8)))
        RoundButton(row, "＋ Tambah pengguna", self.add_user, bg=T.SUCCESS, padx=14, pady=7).pack(side="left")
        RoundButton(row, "Ubah", self.edit_user, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=14, pady=7).pack(side="left", padx=px(8))
        RoundButton(row, "Reset sandi", self.reset_pw, bg=T.ACCENT, padx=14, pady=7).pack(side="left")
        RoundButton(row, "Hapus", self.delete_user, bg=T.DANGER_SOFT, fg=T.DANGER, padx=14, pady=7).pack(side="right")
        wrap, self.utree = make_tree(c, [
            ("user", "Pengguna", 130, "w"), ("nama", "Nama lengkap", 220, "w"), ("role", "Peran", 80, "center"),
            ("aktif", "Status", 80, "center"), ("masuk", "Terakhir masuk", 150, "center"),
            ("dibuat", "Dibuat", 150, "center")], height=7)
        wrap.pack(fill="x", padx=px(18), pady=(0, px(16)))
        self.fill_users()

    def fill_users(self):
        self.utree.delete(*self.utree.get_children())
        for u in self.store.users:
            self.utree.insert("", "end", iid=u["username"], tags=() if u.get("aktif", True) else ("nonaktif",),
                              values=(u["username"], u["nama"], u["role"], "Aktif" if u.get("aktif", True) else "Nonaktif",
                                      u.get("terakhir_masuk") or "-", u.get("dibuat", "")))
        zebra(self.utree)

    def selected_user(self):
        sel = self.utree.selection()
        return self.store.find_user(sel[0]) if sel else None

    def add_user(self):
        UserDialog(self, self.app, None, self.fill_users)

    def edit_user(self):
        u = self.selected_user()
        if not u:
            Toast.show(self, "Pilih pengguna dulu", "warn")
            return
        UserDialog(self, self.app, u, self.fill_users)

    def reset_pw(self):
        u = self.selected_user()
        if not u:
            Toast.show(self, "Pilih pengguna dulu", "warn")
            return

        def do(value):
            try:
                self.store.set_password(u["username"], value, self.app.user)
            except ValueError as exc:
                Toast.show(self, str(exc), "error")
                return
            Toast.show(self, f"Sandi {u['username']} diganti", "success")

        PromptDialog(self, "Reset kata sandi", f"Masukkan kata sandi baru untuk {u['username']}.", do,
                     ok_text="Simpan sandi", input_label="Kata sandi baru (min. 6 karakter)", show="•", height=310,
                     allow_empty=False)

    def delete_user(self):
        u = self.selected_user()
        if not u:
            Toast.show(self, "Pilih pengguna dulu", "warn")
            return
        if messagebox.askyesno("Hapus pengguna", f"Hapus akun {u['username']}?", parent=self):
            try:
                self.store.delete_user(u["username"], self.app.user)
            except ValueError as exc:
                Toast.show(self, str(exc), "error")
                return
            self.fill_users()

    # ---------- data & cadangan ----------
    def tab_data(self):
        st = self.store
        c = self.card("Berkas data", f"Semua data tersimpan otomatis di {os.path.basename(st.path)}")
        size = os.path.getsize(st.path) / 1024 if os.path.exists(st.path) else 0
        info = (f"Lokasi: {st.path}\nUkuran: {dec(size, 1)} KB   •   {len(st.products)} barang, {len(st.transactions)} transaksi, "
                f"{len(st.opnames)} opname, {len(st.orders)} pesanan, {len(st.logs)} log")
        tk.Label(c, text=info, font=F(9), fg=T.MUTED, bg=T.CARD, justify="left", anchor="w", wraplength=px(900)).pack(
            fill="x", padx=px(18))
        row = tk.Frame(c, bg=T.CARD)
        row.pack(fill="x", padx=px(18), pady=(px(10), px(16)))
        RoundButton(row, "Buat cadangan (.json)", self.backup, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=14, pady=8).pack(side="left")
        RoundButton(row, "Pulihkan dari berkas", self.restore, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=14, pady=8).pack(
            side="left", padx=px(8))
        RoundButton(row, "Cadangkan sekarang", self.backup_now, bg=T.ACCENT, padx=14, pady=8).pack(side="left")

        c2 = self.card("Cadangan otomatis", "Salinan dibuat setiap aplikasi ditutup")
        self.auto_var = tk.BooleanVar(value=st.settings.get("auto_backup", True))
        self.keep_var = tk.StringVar(value=str(st.settings.get("backup_keep", 7)))
        row = tk.Frame(c2, bg=T.CARD)
        row.pack(fill="x", padx=px(18), pady=(0, px(6)))
        tk.Checkbutton(row, text="Aktifkan cadangan otomatis", variable=self.auto_var, command=self.save_auto,
                       bg=T.CARD, activebackground=T.CARD, font=F(10), fg=T.TEXT, selectcolor="white").pack(side="left")
        tk.Label(row, text="Simpan", font=F(10), bg=T.CARD, fg=T.TEXT).pack(side="left", padx=(px(20), px(6)))
        ent = styled_entry(row, self.keep_var, width=5, justify="center")
        ent.pack(side="left", ipady=px(4))
        ent.bind("<FocusOut>", lambda e: self.save_auto())
        tk.Label(row, text="salinan terakhir", font=F(10), bg=T.CARD, fg=T.TEXT).pack(side="left", padx=px(6))
        wrap, self.btree = make_tree(c2, [("nama", "Berkas", 260, "w"), ("waktu", "Dibuat", 140, "center"),
                                          ("size", "Ukuran", 90, "e")], height=4)
        wrap.pack(fill="x", padx=px(18), pady=(px(6), px(8)))
        for name, full, size_b, when in st.list_backups():
            self.btree.insert("", "end", iid=full, values=(name, when, f"{dec(size_b / 1024, 1)} KB"))
        zebra(self.btree)
        RoundButton(c2, "Pulihkan cadangan terpilih", self.restore_selected, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=14,
                    pady=8).pack(anchor="e", padx=px(18), pady=(0, px(16)))

        c3 = self.card("Data Sakinah Mart, validasi & reset", "Data resmi berasal dari Excel Sakinah Mart; validasi memeriksa kelengkapannya")
        for text, cmd, bg, fg in (
                ("✅ Validasi data Sakinah Mart (50 barang & 100 transaksi)", self.validate_sakinah, T.SUCCESS_SOFT, T.SUCCESS),
                ("Hapus transaksi & pesanan bertanda contoh (data Excel tidak terhapus)", self.remove_demo, T.PRIMARY_SOFT, T.TEXT),
                ("Reset: 50 barang Sakinah Mart tanpa transaksi", lambda: self.reset("bersih"), T.WARN_SOFT, T.WARN),
                ("Reset: kosongkan semua barang & transaksi", lambda: self.reset("kosong"), T.DANGER_SOFT, T.DANGER),
                ("Reset: kembalikan data Sakinah Mart dari Excel (50 barang + 100 transaksi)", lambda: self.reset("demo"), T.DANGER_SOFT, T.DANGER)):
            RoundButton(c3, text, cmd, bg=bg, fg=fg, padx=14, pady=8).pack(fill="x", padx=px(18), pady=px(4))
        tk.Label(c3, text="", bg=T.CARD).pack(pady=px(4))

    def save_auto(self):
        self.store.settings["auto_backup"] = bool(self.auto_var.get())
        self.store.settings["backup_keep"] = max(1, min(60, parse_int(self.keep_var.get()) or 7))
        self.store.save()

    def backup(self):
        default = f"sakinah_mart_backup_{dt.date.today().isoformat()}.json"
        path = filedialog.asksaveasfilename(parent=self, defaultextension=".json", initialfile=default,
                                            filetypes=[("JSON", "*.json")])
        if path:
            ok = self.store.save(path)
            Toast.show(self, "Cadangan disimpan" if ok else "Gagal menyimpan cadangan", "success" if ok else "error")

    def backup_now(self):
        path = self.store.auto_backup()
        Toast.show(self, "Cadangan dibuat di folder backup" if path else "Gagal membuat cadangan", "success" if path else "error")
        self.render_tab()

    def do_restore(self, path):
        if not self.app.can("restore"):
            Toast.show(self, "Hanya Admin yang boleh memulihkan data", "error")
            return
        if not messagebox.askyesno("Pulihkan data", "Seluruh data saat ini akan diganti dengan isi cadangan.\nLanjutkan?",
                                   parent=self):
            return
        if self.store.import_file(path):
            self.store.log_event(self.app.user, "Pulihkan data", os.path.basename(path))
            self.store.save()
            self.app.on_data_replaced()
            Toast.show(self, "Data berhasil dipulihkan", "success")
        else:
            Toast.show(self, "Berkas cadangan tidak valid", "error")

    def restore(self):
        path = filedialog.askopenfilename(parent=self, filetypes=[("JSON", "*.json")])
        if path:
            self.do_restore(path)

    def restore_selected(self):
        sel = self.btree.selection()
        if not sel:
            Toast.show(self, "Pilih cadangan pada daftar", "warn")
            return
        self.do_restore(sel[0])

    def validate_sakinah(self):
        report = validate_sakinah_dataset(self.store)
        self.store.log_event(self.app.user, "Validasi data Sakinah Mart",
                             "LULUS" if report["ok"] else "%d masalah" % len(report["problems"]))
        TextViewer(self, "Validasi data Sakinah Mart", report["text"], "Laporan_Validasi_Sakinah_Mart.txt",
                   subtitle="Perbandingan database aplikasi dengan data Excel", width=900, height=720)

    def load_demo(self):
        added = self.store.seed_demo(self.app.user)
        self.store.save()
        self.app.update_alerts()
        Toast.show(self, f"{added} transaksi Excel baru ditambahkan (yang sudah ada dilewati)", "success")

    def remove_demo(self):
        n = self.store.remove_demo(self.app.user)
        self.app.update_alerts()
        Toast.show(self, f"{n} transaksi contoh dihapus", "success")

    def reset(self, mode):
        if not self.app.can("reset"):
            Toast.show(self, "Hanya Admin yang boleh mereset data", "error")
            return
        label = {"bersih": "semua transaksi, opname, dan pesanan dihapus (50 barang Sakinah Mart dipertahankan)",
                 "kosong": "semua barang, transaksi, opname, dan pesanan dihapus",
                 "demo": "seluruh data dikembalikan ke data Excel Sakinah Mart (50 barang, 100 transaksi)"}[mode]

        def do(_):
            self.store.factory_reset(mode, self.app.user)
            self.app.on_data_replaced()
            Toast.show(self, "Data berhasil direset", "success")

        PromptDialog(self, "Reset data", f"Tindakan ini tidak bisa dibatalkan: {label}.\nPengguna dan sandi tetap.", do,
                     ok_text="Reset data", danger=True, expect="RESET", height=340)

    def on_show(self):
        self.build_tabs()
        self.render_tab()


# ==============================================================================
#  HALAMAN BANTUAN
# ==============================================================================
HELP_SECTIONS = [
    ("Alur kerja observasi", [
        "1. Buka Pengaturan > Operasional dan isi tanggal mulai observasi. Tanggal itu menjadi Hari ke-1.",
        "2. Pada Data barang, isi kode, nama, kategori, satuan, stok awal, stok minimum, dan harga per unit. Stok awal "
        "dicatat satu kali saja, yaitu jumlah barang yang benar-benar ada saat observasi dimulai.",
        "3. Setiap hari catat barang masuk (hasil produksi, pembelian, retur) dan barang keluar (penjualan, rusak, "
        "kedaluwarsa) pada halaman Transaksi. Banyak barang bisa dicatat sekaligus.",
        "4. Lakukan Stock opname secara berkala untuk mencocokkan stok fisik dengan stok sistem.",
        "5. Di akhir observasi buka Laporan dan Analisis, lalu ekspor dengan tombol Format formulir agar kolom "
        "sesuai tabel pengamatan: Kode, Nama, Kategori, Satuan, Stok Awal, Stok Minimum, Harga per Unit, Tanggal, "
        "Jenis, Jumlah, dan Keterangan."]),
    ("Rumus yang dipakai", [
        "Stok akhir = stok awal + total masuk - total keluar (transaksi dibatalkan tidak dihitung).",
        "Nilai persediaan = stok akhir x harga per unit.   Perkiraan laba kotor = penjualan x (harga - HPP).",
        "Status stok: Habis (0), Menipis (≤ minimum), Waspada (≤ 150% minimum), Aman (di atasnya).",
        "Titik pesan ulang (ROP) = rata-rata keluar harian x lead time + stok minimum.",
        "Target stok = rata-rata keluar harian x (lead time + cakupan) + stok minimum.",
        "Perputaran = total keluar / rata-rata stok; DOI = jumlah hari periode / perputaran.",
        "Kelas ABC: A = barang yang membentuk 80% nilai pemakaian, B = 15% berikutnya, C = sisanya."]),
    ("Aturan pengaman data", [
        "Transaksi keluar ditolak bila membuat saldo stok negatif, termasuk bila tanggalnya dimundurkan.",
        "Transaksi tidak dihapus, hanya dibatalkan, sehingga jejak audit tetap ada. Pembatalan transaksi masuk ditolak "
        "bila membuat saldo hari berikutnya negatif.",
        "Barang yang sudah punya transaksi tidak bisa dihapus; nonaktifkan saja.",
        "Opname yang sudah diterapkan tidak bisa diubah. Selisihnya dicatat sebagai transaksi 'Penyesuaian opname'.",
        "Semua perubahan penting tercatat pada Log aktivitas beserta nama pengguna dan waktunya."]),
    ("Peran pengguna", [
        "Admin: seluruh fitur, termasuk ubah/batalkan transaksi, hapus barang, terapkan opname, pengaturan, "
        "kelola pengguna, pulihkan dan reset data.",
        "Staf: mencatat transaksi, menambah/mengubah barang, membuat pesanan, menyimpan draft opname, melihat "
        "riwayat, laporan, dan analisis, serta mengganti sandi sendiri.",
        "Akun awal: admin / snackberkah123 dan staf / staf12345. Segera ganti sandi di Pengaturan > Keamanan."]),
    ("Pintasan keyboard", [
        "F1 – F8   pindah ke 8 halaman pertama di sidebar        F9   simpan transaksi (halaman Transaksi)",
        "Ctrl + F  fokus ke kolom pencarian                      Ctrl + N   tambah data baru pada halaman aktif",
        "Ctrl + E  ekspor halaman aktif ke CSV                    F11   layar penuh      Esc   keluar layar penuh",
        "Pada Stock opname: Enter atau F2 mengisi hitungan baris terpilih, Enter lagi lanjut ke baris berikutnya.",
        "Pada kolom tanggal: ketik TTTT-BB-HH, atau 'Hari ke-N', atau klik ikon kalender."]),
    ("Format impor CSV", [
        "Barang: Kode Barang, Nama Barang/Produk, Kategori, Satuan, Stok Awal, Stok Minimum, Harga per Unit "
        "(opsional HPP dan Lokasi). Pemisah koma, titik koma, atau tab dikenali otomatis.",
        "Transaksi: Tanggal Transaksi (atau 'Hari ke-N'), Kode Barang, Jenis Transaksi (Masuk/Keluar), Jumlah "
        "Transaksi, Keterangan. Gunakan tombol 'Simpan templat' pada dialog impor untuk contoh berkas."]),
]


class BantuanPage(tk.Frame):
    title = "Bantuan"
    subtitle = "Panduan penggunaan, rumus, dan pintasan"

    def __init__(self, master, app):
        super().__init__(master, bg=T.BG)
        self.app = app
        scroll = ScrollFrame(self, bg=T.BG)
        scroll.pack(fill="both", expand=True)
        body = scroll.inner
        hero = card_frame(body)
        hero.pack(fill="x", padx=px(22), pady=(px(18), px(8)))
        self._hero_logo = sakinah_logo("clean", px(160))
        if self._hero_logo:
            tk.Label(hero, image=self._hero_logo, bg=T.CARD).pack(anchor="w", padx=px(18), pady=(px(14), 0))
        tk.Label(hero, text=f"{APP_NAME}  •  versi {APP_VERSION}", font=F(15, "bold"), fg=T.PRIMARY, bg=T.CARD,
                 anchor="w").pack(fill="x", padx=px(18), pady=(px(16), 0))
        tk.Label(hero, text="Aplikasi pencatatan persediaan Minimarket Sakinah Mart. Mengikuti struktur formulir "
                            "observasi inventory sehingga data siap dianalisis dan dilaporkan.",
                 font=F(10), fg=T.MUTED, bg=T.CARD, anchor="w", justify="left", wraplength=px(900)).pack(
            fill="x", padx=px(18), pady=(px(4), px(16)))
        mapping = card_frame(body)
        mapping.pack(fill="x", padx=px(22), pady=px(8))
        section_title(mapping, "Kolom formulir observasi dan letaknya di aplikasi", size=12).pack(
            anchor="w", padx=px(18), pady=(px(16), px(6)))
        wrap, tree = make_tree(mapping, [("kolom", "Kolom formulir", 200, "w"), ("fitur", "Di aplikasi", 420, "w"),
                                         ("catatan", "Catatan", 300, "w")], height=11)
        wrap.pack(fill="x", padx=px(18), pady=(0, px(16)))
        for row in (("Kode Barang", "Data barang > Kode", "Unik, mis. PJ001"),
                    ("Nama Barang/Produk", "Data barang > Nama", "Cantumkan ukuran produk"),
                    ("Kategori", "Data barang > Kategori", "Mis. Buah, Food, Sembako"),
                    ("Satuan", "Data barang > Satuan", "Bungkus / Paket"),
                    ("Stok Awal", "Data barang > Stok awal", "Dicatat sekali di awal observasi"),
                    ("Stok Minimum", "Data barang > Stok minimum", "Dasar peringatan & pesan ulang"),
                    ("Harga per Unit", "Data barang > Harga per unit", "Harga jual produk jadi"),
                    ("Tanggal Transaksi", "Transaksi > Tanggal (dan Hari ke-N)", "Tidak boleh di masa depan"),
                    ("Jenis Transaksi", "Transaksi > Masuk / Keluar", ""),
                    ("Jumlah Transaksi", "Transaksi > daftar barang", "Satuan sama dengan satuan barang"),
                    ("Keterangan", "Transaksi > Keterangan", "Penjualan, hasil produksi, retur, rusak, dll.")):
            tree.insert("", "end", values=row)
        zebra(tree)
        for title, lines in HELP_SECTIONS:
            card = card_frame(body)
            card.pack(fill="x", padx=px(22), pady=px(8))
            section_title(card, title, size=12).pack(anchor="w", padx=px(18), pady=(px(16), px(6)))
            for line in lines:
                tk.Label(card, text="•  " + line, font=F(10), fg=T.TEXT, bg=T.CARD, anchor="w", justify="left",
                         wraplength=px(940)).pack(fill="x", padx=px(18), pady=px(2))
            tk.Frame(card, bg=T.CARD, height=px(12)).pack()
        tk.Frame(body, bg=T.BG, height=px(18)).pack()

    def on_show(self):
        pass


# ==============================================================================
#  KERANGKA APLIKASI
# ==============================================================================
ADMIN_ONLY = {"hapus_produk", "batal_trx", "ubah_trx", "terapkan_opname", "pengaturan", "pengguna",
              "reset", "restore", "hapus_supplier", "hapus_order", "hapus_log"}


class App:
    NAV = [("dashboard", "📊", "Dashboard", "F1"), ("transaksi", "🔁", "Transaksi", "F2"),
           ("riwayat", "🧾", "Riwayat", "F3"), ("barang", "🛒", "Data barang", "F4"),
           ("kartu", "📇", "Kartu stok", "F5"), ("opname", "📋", "Stock opname", "F6"),
           ("pesanan", "🚚", "Pesanan", "F7"), ("analisis", "🔬", "Analisis", "F8"),
           ("laporan", "📑", "Laporan", ""), ("supplier", "🏭", "Pemasok", ""),
           ("log", "🕘", "Log aktivitas", ""), ("pengaturan", "⚙️", "Pengaturan", ""),
           ("bantuan", "❓", "Bantuan", "")]

    PAGE_CLASSES = {"dashboard": DashboardPage, "transaksi": TransaksiPage, "riwayat": RiwayatPage,
                    "barang": BarangPage, "kartu": KartuStokPage, "opname": OpnamePage, "pesanan": PesananPage,
                    "analisis": AnalisisPage, "laporan": LaporanPage, "supplier": SupplierPage, "log": LogPage,
                    "pengaturan": PengaturanPage, "bantuan": BantuanPage}

    def __init__(self, root):
        self.root = root
        init_theme(root)
        self.store = Store()
        self.user, self.user_name, self.role = "", "", "Staf"
        self.pages, self.nav_items, self.current = {}, {}, None
        self.shell = None
        root.title(APP_NAME)
        try:
            self._window_icon = sakinah_logo("clean", 64)
            root.iconphoto(True, self._window_icon)
        except Exception:
            pass
        root.configure(bg=T.BG)
        root.minsize(px(1100), px(650))
        self.setup_styles()
        self.maximize()
        root.bind("<F11>", lambda e: self.toggle_fullscreen())
        root.bind("<Escape>", lambda e: root.attributes("-fullscreen", False))
        for i, (key, *_rest) in enumerate(self.NAV[:8], start=1):
            root.bind(f"<F{i}>", lambda e, k=key: self.go(k) if self.shell else None)
        root.bind("<F9>", lambda e: self.shortcut("save_batch"))
        for seq in ("<Control-f>", "<Control-F>"):
            root.bind(seq, lambda e: self.shortcut("focus_search"))
        for seq in ("<Control-n>", "<Control-N>"):
            root.bind(seq, lambda e: self.shortcut("new_item"))
        for seq in ("<Control-e>", "<Control-E>"):
            root.bind(seq, lambda e: self.shortcut("export"))
        root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.show_login()

    # ---------- izin ----------
    def can(self, action):
        return self.role == "Admin" or action not in ADMIN_ONLY

    # ---------- jendela ----------
    def maximize(self):
        root = self.root
        sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
        root.geometry(f"{sw}x{sh - px(60)}+0+0")
        try:
            root.state("zoomed")
        except tk.TclError:
            try:
                root.attributes("-zoomed", True)
            except tk.TclError:
                pass

    def toggle_fullscreen(self):
        cur = bool(self.root.attributes("-fullscreen"))
        self.root.attributes("-fullscreen", not cur)

    def setup_styles(self):
        style = ttk.Style(self.root)
        style.theme_use("clam")
        style.configure("Pat.Treeview", background="#FFFFFF", fieldbackground="#FFFFFF", foreground=T.TEXT,
                        rowheight=px(30), font=F(10), borderwidth=0, relief="flat")
        style.configure("Pat.Treeview.Heading", background=T.PRIMARY, foreground="white", font=F(10, "bold"),
                        relief="flat", padding=(px(8), px(8)), borderwidth=0)
        style.map("Pat.Treeview.Heading", background=[("active", T.PRIMARY_DARK)])
        style.map("Pat.Treeview", background=[("selected", T.PRIMARY_SOFT2)], foreground=[("selected", T.TEXT)])
        style.configure("TCombobox", fieldbackground="#FDFFFD", background=T.PRIMARY_SOFT, arrowcolor=T.PRIMARY,
                        bordercolor=T.BORDER, lightcolor=T.BORDER, darkcolor=T.BORDER, padding=px(5), foreground=T.TEXT)
        style.map("TCombobox", fieldbackground=[("readonly", "#FDFFFD")], bordercolor=[("focus", T.PRIMARY)])
        style.configure("Vertical.TScrollbar", background="#D3E5D8", troughcolor=T.BG, bordercolor=T.BG,
                        arrowcolor=T.MUTED, relief="flat", gripcount=0)
        style.map("Vertical.TScrollbar", background=[("active", T.SUBTLE)])
        self.root.option_add("*TCombobox*Listbox.font", f"{{{T.FONT}}} 10")
        self.root.option_add("*TCombobox*Listbox.selectBackground", T.PRIMARY)

    def clear_root(self):
        Toast._dismiss()
        for w in self.root.winfo_children():
            w.destroy()
        self.shell, self.pages, self.nav_items, self.current = None, {}, {}, None

    # ---------- login & shell ----------
    def show_login(self):
        self.clear_root()
        LoginPage(self.root, self).pack(fill="both", expand=True)

    def show_main(self, user):
        self.user, self.user_name, self.role = user["username"], user.get("nama", user["username"]), user["role"]
        self.clear_root()
        self.shell = tk.Frame(self.root, bg=T.BG)
        self.shell.pack(fill="both", expand=True)
        self.shell.columnconfigure(1, weight=1)
        self.shell.rowconfigure(0, weight=1)
        self.build_sidebar()
        main = tk.Frame(self.shell, bg=T.BG)
        main.grid(row=0, column=1, sticky="nsew")
        main.rowconfigure(1, weight=1)
        main.columnconfigure(0, weight=1)
        self.build_topbar(main)
        self.content = tk.Frame(main, bg=T.BG)
        self.content.grid(row=1, column=0, sticky="nsew")
        self.content.rowconfigure(0, weight=1)
        self.content.columnconfigure(0, weight=1)
        for key, cls in self.PAGE_CLASSES.items():
            self.pages[key] = cls(self.content, self)
        self.update_alerts()
        self.go("dashboard")
        self.tick()

    def build_sidebar(self):
        side = tk.Frame(self.shell, bg=T.SIDEBAR, width=px(250))
        side.grid(row=0, column=0, sticky="ns")
        side.grid_propagate(False)
        side.pack_propagate(False)
        brand = tk.Frame(side, bg=T.SIDEBAR)
        brand.pack(fill="x", padx=px(20), pady=(px(18), px(12)))
        tk.Label(brand, text="🛒", font=FE(24), bg=T.SIDEBAR).pack(side="left")
        names = tk.Frame(brand, bg=T.SIDEBAR)
        names.pack(side="left", padx=(px(10), 0))
        tk.Label(names, text="Sakinah Mart", font=F(15, "bold"), fg="white", bg=T.SIDEBAR, anchor="w").pack(anchor="w")
        self.brand_sub = tk.Label(names, text="", font=F(9), fg=T.ACCENT, bg=T.SIDEBAR, anchor="w")
        self.brand_sub.pack(anchor="w")
        self.update_branding()
        bottom = tk.Frame(side, bg=T.SIDEBAR)
        bottom.pack(side="bottom", fill="x", padx=px(16), pady=px(12))
        user = tk.Frame(bottom, bg=T.SIDEBAR_HOVER)
        user.pack(fill="x")
        tk.Label(user, text="👤", font=FE(13), bg=T.SIDEBAR_HOVER).pack(side="left", padx=px(10), pady=px(8))
        info = tk.Frame(user, bg=T.SIDEBAR_HOVER)
        info.pack(side="left", fill="x", expand=True)
        tk.Label(info, text=trunc(self.user_name, 20), font=F(10, "bold"), fg="white", bg=T.SIDEBAR_HOVER,
                 anchor="w").pack(fill="x")
        tk.Label(info, text=f"{self.role}  •  {self.user}", font=F(8), fg=T.SIDEBAR_MUTED, bg=T.SIDEBAR_HOVER,
                 anchor="w").pack(fill="x")
        RoundButton(bottom, "Keluar", self.logout, bg="#1B5E35", padx=14, pady=6, parent_bg=T.SIDEBAR).pack(
            fill="x", pady=(px(8), 0))
        nav = tk.Frame(side, bg=T.SIDEBAR)
        nav.pack(fill="both", expand=True)
        for key, icon, text, hint in self.NAV:
            item = NavItem(nav, icon, text, hint, lambda k=key: self.go(k))
            item.pack(fill="x", pady=0)
            self.nav_items[key] = item

    def build_topbar(self, parent):
        bar = tk.Frame(parent, bg=T.BG)
        bar.grid(row=0, column=0, sticky="ew", padx=px(24), pady=(px(14), 0))
        titles = tk.Frame(bar, bg=T.BG)
        titles.pack(side="left")
        self.title_lbl = tk.Label(titles, text="", font=F(19, "bold"), fg=T.TEXT, bg=T.BG, anchor="w")
        self.title_lbl.pack(anchor="w")
        self.sub_lbl = tk.Label(titles, text="", font=F(10), fg=T.MUTED, bg=T.BG, anchor="w")
        self.sub_lbl.pack(anchor="w")
        right = tk.Frame(bar, bg=T.BG)
        right.pack(side="right")
        self.role_lbl = tk.Label(right, text=f"● {self.role}", font=F(9, "bold"), fg=T.INFO, bg=T.INFO_SOFT,
                                 padx=px(10), pady=px(4))
        self.role_lbl.pack(side="right", padx=(px(10), 0))
        self.bell = tk.Label(right, text="🔔 0", font=F(9, "bold"), bg=T.SUCCESS_SOFT, fg=T.SUCCESS,
                             padx=px(10), pady=px(4), cursor="hand2")
        self.bell.bind("<Button-1>", lambda e: self.go("analisis"))
        self.bell.pack(side="right", padx=(px(10), 0))
        flat_button(right, "⛶ Layar penuh", self.toggle_fullscreen, bg="#E6F1E8", fg=T.TEXT, font=F(9, "bold"),
                    padx=px(10), pady=px(4)).pack(side="right", padx=(px(10), 0))
        clock = tk.Frame(right, bg=T.BG)
        clock.pack(side="right")
        self.clock_lbl = tk.Label(clock, text="", font=F(15, "bold"), fg=T.TEXT, bg=T.BG, anchor="e")
        self.clock_lbl.pack(anchor="e")
        self.date_lbl = tk.Label(clock, text="", font=F(9), fg=T.MUTED, bg=T.BG, anchor="e")
        self.date_lbl.pack(anchor="e")

    # ---------- navigasi ----------
    def go(self, key):
        if key not in self.pages:
            return
        if self.current and self.current in self.pages and hasattr(self.pages[self.current], "end_edit"):
            self.pages[self.current].end_edit()
        for k, page in self.pages.items():
            if k != key:
                page.grid_remove()
        page = self.pages[key]
        page.grid(row=0, column=0, sticky="nsew")
        for k, item in self.nav_items.items():
            item.set_active(k == key)
        self.title_lbl.configure(text=page.title)
        self.sub_lbl.configure(text=page.subtitle)
        self.current = key
        page.update_idletasks()
        page.on_show()

    def open_kartu(self, kode):
        self.go("kartu")
        self.pages["kartu"].show_product(kode)

    def shortcut(self, action):
        if not self.shell or self.current not in self.pages:
            return
        page = self.pages[self.current]
        fn = getattr(page, action, None)
        if callable(fn):
            fn()

    def tick(self):
        if not self.shell or not self.shell.winfo_exists():
            return
        now = dt.datetime.now()
        self.clock_lbl.configure(text=now.strftime("%H:%M:%S"))
        self.date_lbl.configure(text=tgl_panjang(now.date()))
        self.root.after(1000, self.tick)

    def update_alerts(self):
        if not self.shell:
            return
        n = len(self.store.low_stock())
        if n:
            self.bell.configure(text=f"🔔 {n} stok menipis", bg=T.WARN_SOFT, fg=T.WARN)
        else:
            self.bell.configure(text="🔔 Stok aman", bg=T.SUCCESS_SOFT, fg=T.SUCCESS)
        if "barang" in self.nav_items:
            self.nav_items["barang"].set_count(n)
        if "pesanan" in self.nav_items:
            open_orders = sum(1 for o in self.store.orders if o["status"] in ("Draft", "Dipesan"))
            self.nav_items["pesanan"].set_count(open_orders)

    def update_branding(self):
        if hasattr(self, "brand_sub") and self.brand_sub.winfo_exists():
            self.brand_sub.configure(text=trunc(self.store.settings["nama_usaha"], 26))
        self.root.title(f"{APP_NAME}  -  {self.store.settings['nama_usaha']}")

    def on_data_replaced(self):
        """Dipanggil setelah data dipulihkan atau direset."""
        self.update_branding()
        if not self.store.find_user(self.user):
            self.show_login()
            return
        self.update_alerts()
        if self.current:
            self.go(self.current)

    def logout(self):
        if messagebox.askyesno("Keluar", "Keluar dari sesi ini?", parent=self.root):
            self.store.log_event(self.user, "Keluar", "Logout")
            self.store.save()
            self.show_login()

    def on_close(self):
        self.store.save()
        self.store.auto_backup()
        self.root.destroy()

# ==============================================================================
#  LAPISAN DESAIN MODERN (tema terang/gelap, Command Palette, notifikasi)
#  Dipasang di atas kelas asli tanpa mengubah logika bisnis.
# ==============================================================================
# ----------------------------------------------------------------------------
# Design tokens terpusat
# ----------------------------------------------------------------------------
LIGHT = dict(
    PRIMARY="#087A3D", PRIMARY_DARK="#066332", PRIMARY_SOFT="#E8F4EC", PRIMARY_SOFT2="#CFE8D8",
    ACCENT="#B5D928", ACCENT_SOFT="#F3F9DA",
    SIDEBAR="#153D2B", SIDEBAR_HOVER="#1E5039", SIDEBAR_TEXT="#E3F1E8", SIDEBAR_MUTED="#8DB09E",
    BG="#F7FAF5", CARD="#FFFFFF", BORDER="#E5ECE6", TEXT="#153D2B", MUTED="#718078", SUBTLE="#A5B2AA",
    SUCCESS="#2E9E5B", SUCCESS_SOFT="#E3F5E9", DANGER="#D64545", DANGER_SOFT="#FDECEC",
    WARN="#E39A1B", WARN_SOFT="#FDF3E1", INFO="#2E8BC0", INFO_SOFT="#E1F1F9",
    VIOLET="#2F9E8F", VIOLET_SOFT="#E0F4F1",
    ZEBRA="#F9FBF8", HEAD="#EFF5EF", CHIP="#E6F1E8", INPUT="#FFFFFF", HEAD_TEXT="#E2F5E6")
DARK = dict(
    PRIMARY="#2FC16A", PRIMARY_DARK="#0B9A4A", PRIMARY_SOFT="#123A22", PRIMARY_SOFT2="#1B5231",
    ACCENT="#B5D334", ACCENT_SOFT="#27341A",
    SIDEBAR="#0B1F14", SIDEBAR_HOVER="#143023", SIDEBAR_TEXT="#CFE8D6", SIDEBAR_MUTED="#6F917A",
    BG="#08150E", CARD="#0F2418", BORDER="#1F3D2B", TEXT="#E6F4EA", MUTED="#8DB09A", SUBTLE="#5E7F6B",
    SUCCESS="#4CD08A", SUCCESS_SOFT="#123324", DANGER="#F07070", DANGER_SOFT="#3A1D1F",
    WARN="#F0B455", WARN_SOFT="#3A2D14", INFO="#5BB8E0", INFO_SOFT="#13303D",
    VIOLET="#4DC4B3", VIOLET_SOFT="#12332E",
    ZEBRA="#0C1D14", HEAD="#143023", CHIP="#183828", INPUT="#143023", HEAD_TEXT="#DFF5E5")
STATE = {"dark": False}
LITERALS = {}  # warna literal dari kode asli -> token


def apply_palette(dark):
    STATE["dark"] = dark
    for k, v in (DARK if dark else LIGHT).items():
        setattr(T, k, v)
    STATUS_STYLE.update({
        "Habis": (T.DANGER, T.DANGER_SOFT), "Menipis": (T.WARN, T.WARN_SOFT),
        "Waspada": (T.WARN, T.WARN_SOFT), "Aman": (T.SUCCESS, T.SUCCESS_SOFT),
        "Nonaktif": (T.MUTED, T.CHIP)})
    CHART_COLORS[:] = [T.PRIMARY, T.ACCENT, T.VIOLET, T.WARN, T.DANGER, T.SUBTLE,
                          T.INFO, T.SUCCESS, "#B5D334", "#64748B"]
    LITERALS.clear()
    LITERALS.update({"#F7FBF8": T.ZEBRA, "#E6F1E8": T.CHIP, "#FDFFFD": T.INPUT, "#FBFFFB": T.INPUT,
                     "#F9FDF3": T.INPUT, "#EEF5EF": T.CHIP, "#E9F2EB": T.CHIP, "#E2F5E6": T.HEAD_TEXT,
                     "#1B5E35": T.SIDEBAR_HOVER})


def recolor(widget):
    """Ganti warna literal bawaan (cokelat) pada pohon widget dengan token aktif."""
    opts = ("bg", "fg", "background", "foreground", "highlightbackground", "activebackground",
            "disabledbackground", "disabledforeground")
    try:
        for o in opts:
            try:
                val = str(widget.cget(o)).lower()
            except tk.TclError:
                continue
            if val in LITERALS:
                try:
                    widget.configure(**{o: LITERALS[val]})
                except tk.TclError:
                    pass
        if isinstance(widget, RoundButton):
            if widget.base.lower() in LITERALS:
                widget.base = LITERALS[widget.base.lower()]
                widget.hover_color = shade(widget.base, -8)
                widget.press_color = shade(widget.base, -16)
                widget.fg = T.SIDEBAR_TEXT
                widget._draw()
        for child in widget.winfo_children():
            recolor(child)
    except tk.TclError:
        pass


# ----------------------------------------------------------------------------
# Patch komponen
# ----------------------------------------------------------------------------
_orig_make_tree = make_tree


def make_tree(parent, columns, height=10, select="browse"):
    wrap, tree = _orig_make_tree(parent, columns, height, select)
    tree.tag_configure("odd", background=T.ZEBRA)
    tree.tag_configure("even", background=T.CARD)
    tree.tag_configure("waspada", foreground=T.WARN)
    tree.tag_configure("total", background=T.PRIMARY_SOFT, foreground=T.TEXT)
    return wrap, tree


make_tree = make_tree

_orig_render = ChartCard.render


def chart_render(self, draw_fn):
    _orig_render(self, draw_fn)
    if not (MPL_OK and self.fig is not None):
        return
    try:
        self.fig.set_facecolor(T.CARD)
        self.canvas.get_tk_widget().configure(bg=T.CARD)
        for ax in self.fig.axes:
            ax.set_facecolor(T.CARD)
            for sp in ax.spines.values():
                if sp.get_visible():
                    sp.set_edgecolor(T.BORDER)
            for gl in ax.get_xgridlines() + ax.get_ygridlines():
                gl.set_color(T.BORDER)
                gl.set_linewidth(0.6)
            if STATE["dark"]:
                for lbl in ax.get_xticklabels() + ax.get_yticklabels():
                    lbl.set_color(T.MUTED)
            for t in ax.texts:
                if str(t.get_color()).lower() not in ("white", "#ffffff"):
                    t.set_color(T.TEXT)
            leg = ax.get_legend()
            if leg:
                for t in leg.get_texts():
                    t.set_color(T.MUTED)
        self.canvas.draw_idle()
    except Exception:
        pass


ChartCard.render = chart_render


def nav_paint(self, hover):
    if self.active:
        bg, fg, bar = T.PRIMARY_SOFT, T.PRIMARY, T.PRIMARY
    else:
        bg = T.SIDEBAR_HOVER if hover else T.SIDEBAR
        fg, bar = T.SIDEBAR_TEXT, bg
    for w in self.parts + (self.count,):
        w.configure(bg=bg)
    self.bar.configure(bg=bar)
    self.text.configure(fg=fg)
    self.icon.configure(fg=fg)


NavItem._paint = nav_paint

_orig_present = Modal.present


def modal_present(self):
    recolor(self)
    _orig_present(self)


Modal.present = modal_present

_orig_styles = App.setup_styles


def setup_styles(self):
    _orig_styles(self)
    s = ttk.Style(self.root)
    s.configure("Pat.Treeview", background=T.CARD, fieldbackground=T.CARD, foreground=T.TEXT,
                rowheight=px(32))
    s.configure("Pat.Treeview.Heading", background=T.HEAD, foreground=T.MUTED, relief="flat")
    s.map("Pat.Treeview.Heading", background=[("active", T.CHIP)])
    s.map("Pat.Treeview", background=[("selected", T.PRIMARY_SOFT2)], foreground=[("selected", T.TEXT)])
    s.configure("TCombobox", fieldbackground=T.INPUT, background=T.CHIP, arrowcolor=T.MUTED,
                bordercolor=T.BORDER, lightcolor=T.BORDER, darkcolor=T.BORDER, foreground=T.TEXT)
    s.map("TCombobox", fieldbackground=[("readonly", T.INPUT)], bordercolor=[("focus", T.PRIMARY)])
    s.configure("Vertical.TScrollbar", background=T.BORDER, troughcolor=T.BG, bordercolor=T.BG)
    self.root.configure(bg=T.BG)
    self.root.option_add("*TCombobox*Listbox.background", T.CARD)
    self.root.option_add("*TCombobox*Listbox.foreground", T.TEXT)
    self.root.option_add("*TCombobox*Listbox.selectBackground", T.PRIMARY)


App.setup_styles = setup_styles

# Login: panel kiri tetap gelap agar teks putihnya terbaca, latar halaman mengikuti tema
_orig_build_card = LoginPage.build_card


def login_card(self):
    keep = (T.SIDEBAR, T.SIDEBAR_HOVER, T.SIDEBAR_TEXT, T.SIDEBAR_MUTED)
    T.SIDEBAR, T.SIDEBAR_HOVER, T.SIDEBAR_TEXT, T.SIDEBAR_MUTED = "#06461F", "#0A6B33", "#DDF3E2", "#9CC9A8"
    try:
        _orig_build_card(self)
    finally:
        T.SIDEBAR, T.SIDEBAR_HOVER, T.SIDEBAR_TEXT, T.SIDEBAR_MUTED = keep


def login_bg(self, _=None):
    w, h = self.canvas.winfo_width(), self.canvas.winfo_height()
    self.canvas.delete("bg")
    self.canvas.create_rectangle(0, 0, w, h, fill=T.BG, outline="", tags="bg")
    self.canvas.create_oval(-w * .15, -h * .3, w * .45, h * .45, fill=T.PRIMARY_SOFT, outline="", tags="bg")
    self.canvas.create_oval(w * .65, h * .6, w * 1.15, h * 1.3, fill=T.ACCENT_SOFT, outline="", tags="bg")
    self.canvas.tag_lower("bg")


LoginPage.build_card = login_card
LoginPage.draw_background = login_bg


# ----------------------------------------------------------------------------
# Command Palette (Ctrl+K) + pencarian global
# ----------------------------------------------------------------------------
class Palette(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app.root)
        self.app = app
        self.overrideredirect(True)
        self.configure(bg=T.BORDER)
        w, h = px(560), px(400)
        r = app.root
        self.geometry(f"{w}x{h}+{r.winfo_rootx() + (r.winfo_width() - w) // 2}+{r.winfo_rooty() + px(110)}")
        box = tk.Frame(self, bg=T.CARD)
        box.pack(fill="both", expand=True, padx=1, pady=1)
        self.var = tk.StringVar()
        self.entry = styled_entry(box, self.var, width=40, font=F(12))
        self.entry.pack(fill="x", padx=px(14), pady=px(14), ipady=px(7))
        self.lb = tk.Listbox(box, font=F(10), bd=0, highlightthickness=0, activestyle="none",
                             bg=T.CARD, fg=T.TEXT, selectbackground=T.PRIMARY_SOFT2, selectforeground=T.TEXT)
        self.lb.pack(fill="both", expand=True, padx=px(14))
        tk.Label(box, text="↑↓ pilih  •  Enter jalankan  •  Esc tutup  •  ketik kode/nama barang atau no. transaksi",
                 font=F(8), fg=T.MUTED, bg=T.CARD).pack(pady=px(8))
        self.items = []
        self.var.trace_add("write", lambda *a: self.fill())
        self.entry.bind("<Down>", lambda e: self.move(1))
        self.entry.bind("<Up>", lambda e: self.move(-1))
        self.entry.bind("<Return>", lambda e: self.run())
        self.lb.bind("<Double-1>", lambda e: self.run())
        self.bind("<Escape>", lambda e: self.destroy())
        self.bind("<FocusOut>", lambda e: self.after(120, self.check))
        self.fill()
        self.lift()
        self.entry.focus_force()

    def check(self):
        try:
            if self.focus_displayof() is None:
                self.destroy()
        except tk.TclError:
            pass

    def catalog(self):
        a, st = self.app, self.app.store
        out = [(f"{ic}  Buka {tx}", lambda k=k: a.go(k)) for k, ic, tx, _h in a.NAV]
        out += [("➕  Catat barang masuk", lambda: self.trx("Masuk")),
                ("➖  Catat barang keluar", lambda: self.trx("Keluar")),
                ("🛒  Tambah barang baru", lambda: (a.go("barang"), a.pages["barang"].add())),
                ("🚚  Buat pesanan baru", lambda: (a.go("pesanan"), a.pages["pesanan"].add())),
                ("💾  Cadangkan data sekarang", lambda: Toast.show(
                    a.root, "Cadangan dibuat" if st.auto_backup() else "Gagal membuat cadangan")),
                ("🌓  Ganti tema terang/gelap", lambda: toggle_theme(a)),
                ("⛶  Layar penuh", a.toggle_fullscreen)]
        for p in st.sorted_products():
            out.append((f"📇  Kartu stok: {p['kode']} - {p['nama']}", lambda k=p["kode"]: a.open_kartu(k)))
        return out

    def trx(self, jenis):
        self.app.go("transaksi")
        self.app.pages["transaksi"].jenis_var.set(jenis)

    def fill(self):
        q = self.var.get().strip().lower()
        items = [c for c in self.catalog() if not q or q in c[0].lower()]
        if len(q) >= 2:
            hits = [t for t in self.app.store.transactions if q in t["id"].lower() or q in t["nama"].lower()]
            hits.sort(key=trx_key, reverse=True)
            for t in hits[:8]:
                items.append((f"🧾  {t['id']} • {t['jenis']} {t['jumlah']} {t['nama']}",
                              lambda t=t: TrxDetailDialog(self.app.root, self.app, t,
                                                             self.app.update_alerts)))
        self.items = items[:60]
        self.lb.delete(0, "end")
        for label, _ in self.items:
            self.lb.insert("end", "  " + label)
        if self.items:
            self.lb.selection_set(0)

    def move(self, d):
        sel = self.lb.curselection()
        i = max(0, min(len(self.items) - 1, (sel[0] if sel else 0) + d))
        self.lb.selection_clear(0, "end")
        self.lb.selection_set(i)
        self.lb.see(i)
        return "break"

    def run(self):
        sel = self.lb.curselection()
        if not sel:
            return
        fn = self.items[sel[0]][1]
        root = self.app.root
        self.destroy()
        root.after(30, fn)


def open_palette(app):
    if app.shell is None:
        return
    for w in app.root.winfo_children():
        if isinstance(w, Palette):
            w.destroy()
            return
    Palette(app)


# ----------------------------------------------------------------------------
# Pusat notifikasi
# ----------------------------------------------------------------------------
def notifications(app):
    st, out = app.store, []
    for p in st.low_stock():
        stok = st.stock_of(p["kode"])
        habis = stok <= 0
        out.append((T.DANGER if habis else T.WARN, "analisis",
                    f"{'Stok habis' if habis else 'Stok menipis'}: {p['nama']} ({num(stok)}, min {num(p['stok_min'])})"))
    lead = int(st.settings.get("lead_time", 3))
    for o in st.orders:
        if o["status"] == "Dipesan":
            d = parse_date(o["tanggal"])
            if d and (dt.date.today() - d).days > lead:
                out.append((T.WARN, "pesanan", f"Pesanan {o['id']} belum diterima lebih dari {lead} hari"))
    for o in st.opnames:
        if o["status"] != "Diterapkan":
            out.append((T.INFO, "opname", f"Draft opname {o['id']} belum diterapkan"))
    backups = st.list_backups()
    if not backups:
        out.append((T.MUTED, "pengaturan", "Belum ada cadangan otomatis"))
    return out


def show_notifications(app):
    dlg = Modal(app.root, "Notifikasi", 480, 520, "Hal yang perlu ditindaklanjuti")
    items = notifications(app)
    if not items:
        empty_state(dlg.body, "✅", "Tidak ada notifikasi", "Semua stok dan pesanan aman.", bg=T.CARD).pack(pady=px(40))
    else:
        sf = ScrollFrame(dlg.body, bg=T.CARD)
        sf.pack(fill="both", expand=True)
        for color, page, text in items[:40]:
            row = tk.Frame(sf.inner, bg=T.CARD)
            row.pack(fill="x", pady=px(3))
            tk.Label(row, text="●", fg=color, bg=T.CARD).pack(side="left")
            tk.Label(row, text=text, font=F(9), fg=T.TEXT, bg=T.CARD, anchor="w", justify="left",
                     wraplength=px(330)).pack(side="left", fill="x", expand=True, padx=px(6))
            flat_button(row, "Buka", lambda p=page: (dlg.destroy(), app.go(p)), bg=T.PRIMARY_SOFT,
                           fg=T.PRIMARY, font=F(8, "bold"), padx=px(8)).pack(side="right")
    bar = dlg.actions_bar()
    RoundButton(bar, "Tutup", dlg.destroy).pack(side="right")
    dlg.present()


# ----------------------------------------------------------------------------
# Tema & rakitan ulang shell
# ----------------------------------------------------------------------------
def toggle_theme(app):
    dark = not STATE["dark"]
    apply_palette(dark)
    app.store.settings["tema"] = "gelap" if dark else "terang"
    app.store.save()
    app.setup_styles()
    cur, user = app.current or "dashboard", app.store.find_user(app.user)
    app.show_main(user)
    app.go(cur)


_orig_show_main = App.show_main


def show_main(self, user):
    _orig_show_main(self, user)
    try:
        tk.Frame(self.content.master, bg=T.PRIMARY).place(x=0, y=0, relwidth=1, height=px(3))
    except tk.TclError:
        pass
    # tombol di topbar
    right = self.bell.master
    flat_button(right, "☀ Terang" if STATE["dark"] else "🌙 Gelap", lambda: toggle_theme(self),
                   bg=T.CHIP, fg=T.TEXT, font=F(9, "bold"), padx=px(10), pady=px(4)).pack(
        side="right", padx=(px(10), 0))
    flat_button(right, "🔍 Cari…  Ctrl+K", lambda: open_palette(self), bg=T.CHIP, fg=T.MUTED,
                   font=F(9), padx=px(12), pady=px(4)).pack(side="right", padx=(px(10), 0))
    self.bell.unbind("<Button-1>")
    self.bell.bind("<Button-1>", lambda e: show_notifications(self))
    # status backup di sidebar
    side = self.nav_items["dashboard"].master.master
    self.backup_lbl = tk.Label(side, text="", font=F(8), fg=T.SIDEBAR_MUTED, bg=T.SIDEBAR, anchor="w")
    self.backup_lbl.pack(side="bottom", fill="x", padx=px(20))
    self.refresh_backup()
    recolor(self.shell)
    if not self.store.settings.get("onboarding_selesai"):
        self.root.after(600, lambda: OnboardingDialog(self.root, self) if self.shell else None)


def refresh_backup(self):
    b = self.store.list_backups()
    self.backup_lbl.configure(text=f"💾 Cadangan terakhir: {b[0][3]}" if b else "💾 Belum ada cadangan")


App.refresh_backup = refresh_backup
App.show_main = show_main

_orig_go = App.go


def go(self, key):
    _orig_go(self, key)
    if key in self.pages:
        recolor(self.pages[key])
    if hasattr(self, "backup_lbl"):
        self.refresh_backup()


App.go = go

# label putih pada sidebar terang -> teks gelap (brand & kartu pengguna)
_orig_build_sidebar = App.build_sidebar


def build_sidebar(self):
    _orig_build_sidebar(self)
    side = self.shell.winfo_children()[0]

    def fix(w):
        for c in w.winfo_children():
            try:
                if c.cget("fg") == "white" and not isinstance(c, RoundButton):
                    c.configure(fg=T.TEXT)
            except tk.TclError:
                pass
            fix(c)

    fix(side)


App.build_sidebar = build_sidebar




# ==============================================================================
#  EKSTENSI V2: penyimpanan tambahan, undo, kesehatan data, batch/kedaluwarsa,
#  target penjualan, riwayat harga, serah terima shift, label, PDF, onboarding
# ==============================================================================
DEFAULT_SETTINGS.update({"target_harian_rp": 0, "target_mingguan_rp": 0, "expired_warn_days": 14,
                         "onboarding_selesai": False, "tema": "terang"})


def _ensure_ext(self):
    for k in ("price_history", "lots", "shift_notes"):
        if not hasattr(self, k):
            setattr(self, k, [])


_orig_apply_data = Store.apply_data


def _apply_data(self, data):
    _orig_apply_data(self, data)
    self.price_history = list(data.get("price_history", []))
    self.lots = list(data.get("lots", []))
    self.shift_notes = list(data.get("shift_notes", []))


Store.apply_data = _apply_data
_orig_to_dict = Store.to_dict


def _to_dict(self):
    _ensure_ext(self)
    d = _orig_to_dict(self)
    d["price_history"], d["lots"], d["shift_notes"] = self.price_history, self.lots, self.shift_notes
    return d


Store.to_dict = _to_dict
_orig_factory_reset = Store.factory_reset


def _factory_reset(self, mode="demo", user=""):
    _orig_factory_reset(self, mode, user)
    self.price_history, self.lots, self.shift_notes = [], [], []
    self.save()


Store.factory_reset = _factory_reset
_orig_update_product = Store.update_product


def _update_product(self, kode, data, user=""):
    _ensure_ext(self)
    old = dict(self.products[kode])
    _orig_update_product(self, kode, data, user)
    new = self.products[kode]
    if old["harga"] != new["harga"] or old["hpp"] != new["hpp"]:
        self.price_history.append({"waktu": now_str(), "kode": kode, "user": user,
                                   "harga_lama": old["harga"], "harga_baru": new["harga"],
                                   "hpp_lama": old["hpp"], "hpp_baru": new["hpp"]})
        self.save()


Store.update_product = _update_product


def void_many(self, ids, user="", alasan=""):
    """Batalkan beberapa transaksi sekaligus secara atomik (semua atau tidak sama sekali)."""
    ts = [self.find_transaction(i) for i in ids]
    if not ts or any(t is None or t["status"] != "Aktif" for t in ts):
        return False, "Sebagian transaksi sudah dibatalkan atau tidak ditemukan."
    if any(t.get("edit_count") for t in ts):
        return False, "Transaksi sudah diubah; batalkan manual dari Riwayat."
    by = defaultdict(set)
    for t in ts:
        by[t["kode"]].add(t["id"])
    for kode, idset in by.items():
        bad = self.check_ledger(kode, skip_ids=idset)
        if bad:
            return False, (f"Pembatalan membuat saldo {self.products[kode]['nama']} negatif pada "
                           f"{bad[0]} (saldo {bad[1]}).")
    for t in ts:
        t.update({"status": "Dibatalkan", "dibatalkan_oleh": user, "dibatalkan_waktu": now_str(),
                  "alasan_batal": alasan})
    self._dirty = True
    self.log_event(user, "Batalkan transaksi", f"{len(ts)} baris ({alasan or 'tanpa alasan'})")
    self.save()
    return True, f"{len(ts)} transaksi diurungkan, saldo stok dikoreksi."


def add_lot(self, kode, batch, expired, qty, user=""):
    _ensure_ext(self)
    if kode not in self.products:
        raise ValueError("Pilih barang dari daftar.")
    d = parse_date(expired)
    if not d:
        raise ValueError("Tanggal kedaluwarsa tidak valid.")
    if not str(batch).strip():
        raise ValueError("Nomor batch wajib diisi.")
    if int(qty) <= 0:
        raise ValueError("Jumlah batch harus lebih dari 0.")
    n = max([parse_int(x["id"]) for x in self.lots] + [0]) + 1
    lot = {"id": f"LOT{n:04d}", "kode": kode, "batch": str(batch).strip(), "expired": d.isoformat(),
           "qty": int(qty), "status": "Aktif", "dibuat": now_str(), "user": user}
    self.lots.append(lot)
    self.log_event(user, "Catat batch", f"{lot['id']} {kode} exp {lot['expired']}")
    self.save()
    return lot


def lot_rows(self, active_only=False):
    _ensure_ext(self)
    today = dt.date.today()
    rows = []
    for lot in self.lots:
        if active_only and lot["status"] != "Aktif":
            continue
        d = parse_date(lot["expired"])
        r = dict(lot)
        r["sisa_hari"] = (d - today).days if d else None
        r["nama"] = self.products[lot["kode"]]["nama"] if lot["kode"] in self.products else lot["kode"]
        rows.append(r)
    rows.sort(key=lambda r: (r["status"] != "Aktif", r["expired"]))
    return rows


def find_lot(self, lot_id):
    _ensure_ext(self)
    return next((x for x in self.lots if x["id"] == lot_id), None)


def discard_lot(self, lot_id, user=""):
    """Buang sisa batch: mencatat transaksi Keluar 'Kedaluwarsa' sebesar min(qty batch, stok)."""
    lot = self.find_lot(lot_id)
    if not lot or lot["status"] != "Aktif":
        raise ValueError("Batch tidak ditemukan atau sudah selesai.")
    qty = min(lot["qty"], self.stock_of(lot["kode"]))
    if qty <= 0:
        raise StockError("Stok barang ini sudah 0, tidak ada yang bisa dibuang.")
    self.add_transactions([{"kode": lot["kode"], "jumlah": qty}], today_iso(), "Keluar", "Kedaluwarsa",
                          catatan=f"Batch {lot['batch']} ({lot_id})", user=user, ref=lot_id)
    lot["status"], lot["dibuang"] = "Dibuang", qty
    self.save()
    return qty


def close_lot(self, lot_id, user=""):
    lot = self.find_lot(lot_id)
    if lot and lot["status"] == "Aktif":
        lot["status"] = "Selesai"
        self.log_event(user, "Selesaikan batch", lot_id)
        self.save()


def sales_series(self, start, end):
    out = defaultdict(int)
    for t in self.trx_in_range(start, end, jenis="Keluar"):
        if t["alasan"] == "Penjualan":
            out[parse_date(t["tanggal"])] += t["jumlah"] * t["harga"]
    return out


def sales_progress(self):
    today = dt.date.today()
    wk = today - dt.timedelta(days=today.weekday())
    s = self.settings
    return {"hari": sum(self.sales_series(today, today).values()),
            "minggu": sum(self.sales_series(wk, today).values()),
            "target_hari": int(s.get("target_harian_rp", 0)),
            "target_minggu": int(s.get("target_mingguan_rp", 0))}


def shift_snapshot(self):
    today = dt.date.today()
    s = self.summarize(self.trx_in_range(today, today))
    sales = sum(self.sales_series(today, today).values())
    return (f"Hari ini: {s['count']} transaksi, masuk {num(s['masuk_qty'])} unit, keluar "
            f"{num(s['keluar_qty'])} unit, penjualan {rp(sales)}. Stok menipis/habis: {len(self.low_stock())} barang.")


def add_shift_note(self, shift, catatan, user=""):
    _ensure_ext(self)
    if not catatan.strip():
        raise ValueError("Catatan serah terima tidak boleh kosong.")
    note = {"waktu": now_str(), "tanggal": today_iso(), "shift": shift, "user": user,
            "catatan": catatan.strip(), "ringkasan": self.shift_snapshot()}
    self.shift_notes.append(note)
    self.log_event(user, "Serah terima shift", shift)
    self.save()
    return note


def health_check(self):
    """Daftar temuan (tingkat, judul, rincian, halaman) dari pemeriksaan integritas data."""
    _ensure_ext(self)
    out, today = [], dt.date.today()
    seen = defaultdict(list)
    for p in self.products.values():
        seen[p["nama"].strip().lower()].append(p["kode"])
    for name, kodes in seen.items():
        if len(kodes) > 1:
            out.append(("Peringatan", "Nama barang ganda", f"{', '.join(kodes)} memakai nama yang sama", "barang"))
    for kode, p in self.products.items():
        bad = self.check_ledger(kode)
        if bad:
            out.append(("Error", "Saldo negatif", f"{kode} {p['nama']}: saldo {bad[1]} pada {bad[0]}", "kartu"))
        if self.stock_of(kode) != self.stock_on(kode, "9999-12-31"):
            out.append(("Error", "Saldo tidak konsisten", f"{kode}: ringkasan stok berbeda dari buku besar", "kartu"))
        if p.get("aktif", True):
            if p["harga"] <= 0:
                out.append(("Error", "Harga nol", f"{kode} {p['nama']} belum punya harga jual", "barang"))
            elif p["hpp"] > p["harga"]:
                out.append(("Peringatan", "HPP di atas harga jual", f"{kode} {p['nama']} rugi per unit", "barang"))
            if p["stok_min"] <= 0:
                out.append(("Info", "Stok minimum belum diisi", f"{kode} {p['nama']}", "barang"))
    ids = [t["id"] for t in self.transactions]
    if len(ids) != len(set(ids)):
        out.append(("Error", "Nomor transaksi ganda", "Ada ID transaksi yang muncul lebih dari sekali", "riwayat"))
    orphan = {t["kode"] for t in self.transactions if t["kode"] not in self.products}
    if orphan:
        out.append(("Error", "Transaksi tanpa barang", f"Kode tidak dikenal: {', '.join(sorted(orphan))}", "riwayat"))
    fut = [t for t in self.transactions if t["status"] == "Aktif" and (parse_date(t["tanggal"]) or today) > today]
    if fut:
        out.append(("Peringatan", "Transaksi bertanggal masa depan", f"{len(fut)} transaksi", "riwayat"))
    lead = int(self.settings.get("lead_time", 3))
    for o in self.orders:
        d = parse_date(o["tanggal"])
        if o["status"] == "Dipesan" and d and (today - d).days > lead:
            out.append(("Peringatan", "Pesanan terlambat", f"{o['id']} belum diterima > {lead} hari", "pesanan"))
    for o in self.opnames:
        d = parse_date(o["tanggal"])
        if o["status"] != "Diterapkan" and d and (today - d).days > 7:
            out.append(("Info", "Draft opname menggantung", f"{o['id']} sejak {o['tanggal']}", "opname"))
    for r in self.lot_rows(active_only=True):
        if r["sisa_hari"] is not None and r["sisa_hari"] < 0:
            out.append(("Error", "Batch sudah kedaluwarsa", f"{r['id']} {r['nama']} batch {r['batch']}", "alat"))
    for u in self.users:
        if u.get("aktif", True) and u["password_hash"] in (hash_pw(DEFAULT_PASSWORD), hash_pw(DEFAULT_STAF_PASSWORD)):
            out.append(("Peringatan", "Sandi bawaan belum diganti", f"Akun {u['username']}", "pengaturan"))
    order = {"Error": 0, "Peringatan": 1, "Info": 2}
    out.sort(key=lambda x: order[x[0]])
    return out


for _fn in (void_many, add_lot, lot_rows, find_lot, discard_lot, close_lot, sales_series, sales_progress,
            shift_snapshot, add_shift_note, health_check):
    setattr(Store, _fn.__name__, _fn)


# ---------- PDF bermerek (butuh reportlab; opsional) ----------
def build_pdf(path, store, start, end, user=""):
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
    brand = colors.HexColor(LIGHT["PRIMARY"])
    styles = getSampleStyleSheet()
    mv = store.movement(start, end)
    trxs = store.trx_in_range(start, end)
    s = store.summarize(trxs)
    prods = store.sorted_products(active_only=True)
    nilai = sum(mv[p["kode"]]["akhir"] * p["harga"] for p in prods)
    period = f"{start.isoformat() if start else 'awal'} s.d. {end.isoformat() if end else 'sekarang'}"
    doc = SimpleDocTemplate(path, pagesize=landscape(A4), leftMargin=28, rightMargin=28, topMargin=28,
                            bottomMargin=28, title="Laporan Persediaan")
    el = [Paragraph(f"<b>{store.settings['nama_usaha']}</b>", styles["Title"]),
          Paragraph(f"Laporan persediaan &bull; {period} &bull; dicetak {now_str()} oleh {user or '-'}", styles["Normal"]),
          Spacer(1, 10)]
    kpi = [["Transaksi", "Barang masuk", "Barang keluar", "Nilai keluar", "Nilai persediaan akhir"],
           [str(s["count"]), f"{num(s['masuk_qty'])} unit", f"{num(s['keluar_qty'])} unit",
            rp(s["keluar_nilai"]), rp(nilai)]]
    t = Table(kpi, hAlign="LEFT")
    t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#E8F5EB")),
                           ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#DDEBE0")),
                           ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"), ("PADDING", (0, 0), (-1, -1), 6)]))
    el += [t, Spacer(1, 12)]
    data = [["Kode", "Barang", "Satuan", "Stok awal", "Masuk", "Keluar", "Stok akhir", "Min", "Harga", "Nilai akhir", "Status"]]
    for p in prods:
        m = mv[p["kode"]]
        data.append([p["kode"], trunc(p["nama"], 34), p["satuan"], num(m["awal"]), num(m["masuk"]), num(m["keluar"]),
                     num(m["akhir"]), num(p["stok_min"]), rp(p["harga"]), rp(m["akhir"] * p["harga"]),
                     stock_status(m["akhir"], p["stok_min"])])
    tb = Table(data, repeatRows=1)
    tb.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), brand), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"), ("FONTSIZE", (0, 0), (-1, -1), 8),
                            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F7FBF8")]),
                            ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#DDEBE0")),
                            ("ALIGN", (3, 1), (9, -1), "RIGHT")]))
    el.append(tb)
    doc.build(el)
    return path


class PdfDialog(Modal):
    def __init__(self, master, app):
        super().__init__(master, "Ekspor laporan PDF", 480, 330, "Laporan persediaan bermerek usaha Anda")
        self.app, self.store = app, app.store
        row = tk.Frame(self.body, bg=T.CARD)
        row.pack(fill="x")
        tk.Label(row, text="Dari", font=F(10, "bold"), bg=T.CARD, fg=T.TEXT).grid(row=0, column=0, sticky="w", pady=px(6))
        self.f1 = DateField(row, self.store, value=self.store.observation_start(), bg=T.CARD, width=11, allow_future=True)
        self.f1.grid(row=0, column=1, sticky="w", padx=px(10))
        tk.Label(row, text="Sampai", font=F(10, "bold"), bg=T.CARD, fg=T.TEXT).grid(row=1, column=0, sticky="w", pady=px(6))
        self.f2 = DateField(row, self.store, value=dt.date.today(), bg=T.CARD, width=11, allow_future=True)
        self.f2.grid(row=1, column=1, sticky="w", padx=px(10))
        self.err = tk.Label(self.body, text="", fg=T.DANGER, bg=T.CARD, font=F(9), anchor="w", wraplength=px(420), justify="left")
        self.err.pack(fill="x", pady=px(8))
        bar = self.actions_bar()
        RoundButton(bar, "Batal", self.destroy, bg=T.PRIMARY_SOFT, fg=T.TEXT).pack(side="left")
        RoundButton(bar, "Buat PDF", self.run).pack(side="right")
        self.present()

    def run(self):
        a, b = self.f1.get_date(), self.f2.get_date()
        if not a or not b or a > b:
            self.err.configure(text="Rentang tanggal tidak valid.")
            return
        path = filedialog.asksaveasfilename(parent=self, defaultextension=".pdf", initialfile="laporan_persediaan.pdf",
                                            filetypes=[("PDF", "*.pdf")])
        if not path:
            return
        try:
            build_pdf(path, self.store, a, b, self.app.user)
        except ImportError:
            self.err.configure(text="Pustaka reportlab belum terpasang. Jalankan: pip install reportlab")
            return
        except OSError as exc:
            self.err.configure(text=f"Gagal menulis berkas: {exc}")
            return
        self.destroy()
        Toast.show(self.app.root, "Laporan PDF disimpan", "success")


# ---------- Undo ----------
class UndoBar:
    _cur = None

    @classmethod
    def dismiss(cls):
        if cls._cur is not None:
            try:
                cls._cur.destroy()
            except tk.TclError:
                pass
            cls._cur = None

    @classmethod
    def show(cls, app, text, fn):
        cls.dismiss()
        box = tk.Frame(app.root, bg="#12301D")
        tk.Label(box, text=text, bg="#12301D", fg="white", font=F(10, "bold"), padx=px(14), pady=px(10)).pack(side="left")
        flat_button(box, "↩ Urungkan", lambda: (cls.dismiss(), fn()), bg="#0B9A4A", fg="white", font=F(10, "bold"),
                    padx=px(12), pady=px(6)).pack(side="left", padx=(0, px(10)))
        box.place(relx=0.5, rely=1.0, y=-px(24), anchor="s")
        box.lift()
        cls._cur = box
        box.after(9000, lambda b=box: cls.dismiss() if cls._cur is b else None)


def push_undo(app, ids, label):
    stack = app.__dict__.setdefault("undo_stack", [])
    stack.append({"ids": ids, "label": label})
    del stack[:-20]
    UndoBar.show(app, label, lambda: undo_last(app))


def undo_last(app):
    stack = app.__dict__.get("undo_stack", [])
    if not app.shell or not stack:
        if app.shell:
            Toast.show(app.root, "Tidak ada operasi yang bisa diurungkan", "info")
        return
    item = stack[-1]
    ok, msg = app.store.void_many(item["ids"], app.user, "Urungkan (Undo)")
    if ok:
        stack.pop()
        app.update_alerts()
        page = app.pages.get(app.current)
        if page is not None:
            page.on_show()
    Toast.show(app.root, msg, "success" if ok else "error", ms=4500)


def _wrap_undo(cls, name):
    orig = getattr(cls, name)

    def wrapper(self, *a, **k):
        n = len(self.store.transactions)
        result = orig(self, *a, **k)
        new = self.store.transactions[n:]
        if new:
            push_undo(self.app, [t["id"] for t in new],
                      f"{new[0]['jenis']}: {len(new)} baris tersimpan")
        return result

    setattr(cls, name, wrapper)


_wrap_undo(TransaksiPage, "save_batch")
_wrap_undo(QuickTrxDialog, "save")


# ---------- Halaman Alat bantu ----------
class LotDialog(Modal):
    def __init__(self, master, app, on_done):
        super().__init__(master, "Catat batch & kedaluwarsa", 520, 470, "Satu baris per batch produksi/pembelian")
        self.app, self.store, self.on_done = app, app.store, on_done
        self.pick, self.batch, self.qty = tk.StringVar(), tk.StringVar(value=dt.date.today().strftime("B%Y%m%d")), tk.StringVar(value="10")
        form = tk.Frame(self.body, bg=T.CARD)
        form.pack(fill="x")
        form.grid_columnconfigure(1, weight=1)
        grid_field(form, 0, "Barang", SearchCombo(form, self.store.product_choices(), textvariable=self.pick, width=34), ipady=4)
        grid_field(form, 1, "Nomor batch", styled_entry(form, self.batch, width=28))
        self.exp = DateField(form, None, value=dt.date.today() + dt.timedelta(days=90), bg=T.CARD, allow_future=True)
        grid_field(form, 2, "Tanggal kedaluwarsa", self.exp, ipady=0, sticky="w")
        grid_field(form, 3, "Jumlah batch", styled_entry(form, self.qty, width=12, justify="center"), sticky="w")
        self.err = tk.Label(self.body, text="", fg=T.DANGER, bg=T.CARD, font=F(9), anchor="w", wraplength=px(460), justify="left")
        self.err.pack(fill="x", pady=px(8))
        bar = self.actions_bar()
        RoundButton(bar, "Batal", self.destroy, bg=T.PRIMARY_SOFT, fg=T.TEXT).pack(side="left")
        RoundButton(bar, "Simpan batch", self.save).pack(side="right")
        self.present()

    def save(self):
        try:
            self.store.add_lot(Store.kode_from_choice(self.pick.get()), self.batch.get(), self.exp.iso(),
                               parse_int(self.qty.get()), self.app.user)
        except ValueError as exc:
            self.err.configure(text=str(exc))
            return
        self.on_done()
        self.destroy()


def label_text(p, store):
    w = 34
    lines = ["┌" + "─" * w + "┐"]
    for txt in (f"{p['kode']}   {p.get('lokasi') or '-'}", trunc(p["nama"], w - 2),
                f"{rp(p['harga'])} / {p['satuan']}", f"Min stok: {num(p['stok_min'])}   Stok: {num(store.stock_of(p['kode']))}"):
        lines.append(f"│ {txt:<{w - 2}} │")
    lines.append("└" + "─" * w + "┘")
    return "\n".join(lines)


class AlatPage(tk.Frame):
    title = "Alat bantu"
    subtitle = "Kesehatan data, kedaluwarsa, target penjualan, riwayat harga, serah terima shift, dan label"
    TABS = ["Kesehatan data", "Kedaluwarsa", "Target", "Riwayat harga", "Serah terima", "Label"]

    def __init__(self, master, app):
        super().__init__(master, bg=T.BG)
        self.app, self.store = app, app.store
        self.tab_var = tk.StringVar(value=self.TABS[0])
        bar, row = toolbar(self)
        bar.pack(fill="x", padx=px(22), pady=(px(18), px(8)))
        Segmented(row, self.TABS, self.tab_var, command=self.render_tab, padx=12, pady=6).pack(side="left")
        RoundButton(row, "Laporan PDF", lambda: PdfDialog(self, self.app), bg=T.ACCENT, padx=14, pady=7).pack(side="right")
        self.scroll = ScrollFrame(self, bg=T.BG)
        self.scroll.pack(fill="both", expand=True)

    def card(self, title, sub=""):
        c = card_frame(self.scroll.inner)
        c.pack(fill="x", padx=px(22), pady=px(8))
        section_title(c, title, size=12).pack(anchor="w", padx=px(18), pady=(px(14), 0))
        if sub:
            muted_label(c, sub).pack(anchor="w", padx=px(18), pady=(0, px(8)))
        return c

    def render_tab(self):
        for w in self.scroll.inner.winfo_children():
            w.destroy()
        {"Kesehatan data": self.tab_health, "Kedaluwarsa": self.tab_expiry, "Target": self.tab_target,
         "Riwayat harga": self.tab_price, "Serah terima": self.tab_shift, "Label": self.tab_label}[self.tab_var.get()]()
        self.scroll.scroll_top()

    # --- kesehatan data
    def tab_health(self):
        issues = self.store.health_check()
        c = self.card("Pemeriksaan kesehatan data", f"{len(issues)} temuan  •  klik dua kali untuk membuka halaman terkait")
        row = tk.Frame(c, bg=T.CARD)
        row.pack(fill="x", padx=px(18), pady=(0, px(8)))
        RoundButton(row, "Periksa ulang", self.render_tab, padx=14, pady=7).pack(side="left")
        if not issues:
            empty_state(c, "✅", "Data sehat", "Tidak ada masalah ditemukan.", bg=T.CARD).pack(pady=px(20))
            return
        wrap, self.htree = make_tree(c, [("lv", "Tingkat", 90, "center"), ("judul", "Temuan", 260, "w"),
                                         ("detail", "Rincian", 520, "w")], height=min(14, len(issues) + 1))
        wrap.pack(fill="x", padx=px(18), pady=(0, px(16)))
        self.issue_pages = {}
        for i, (lv, judul, detail, page) in enumerate(issues):
            tag = {"Error": "habis", "Peringatan": "tipis"}.get(lv)
            self.htree.insert("", "end", iid=str(i), tags=(tag,) if tag else (), values=(lv, judul, detail))
            self.issue_pages[str(i)] = page
        zebra(self.htree)
        self.htree.bind("<Double-1>", lambda e: self.open_issue())

    def open_issue(self):
        sel = self.htree.selection()
        if sel:
            self.app.go(self.issue_pages[sel[0]])

    # --- kedaluwarsa
    def tab_expiry(self):
        st = self.store
        warn = int(st.settings.get("expired_warn_days", 14))
        c = self.card("Batch & tanggal kedaluwarsa",
                      "Barang yang dibuang dicatat sebagai transaksi Keluar 'Kedaluwarsa' sehingga stok tetap akurat")
        row = tk.Frame(c, bg=T.CARD)
        row.pack(fill="x", padx=px(18), pady=(0, px(8)))
        RoundButton(row, "＋ Catat batch", lambda: LotDialog(self, self.app, self.render_tab), bg=T.SUCCESS, padx=14, pady=7).pack(side="left")
        RoundButton(row, "Buang sisa batch", self.discard, bg=T.DANGER_SOFT, fg=T.DANGER, padx=14, pady=7).pack(side="left", padx=px(8))
        RoundButton(row, "Tandai selesai", self.close, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=14, pady=7).pack(side="left")
        self.warn_var = tk.StringVar(value=str(warn))
        RoundButton(row, "Simpan", self.save_warn, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=12, pady=7).pack(side="right")
        styled_entry(row, self.warn_var, width=5, justify="center").pack(side="right", ipady=px(5), padx=px(6))
        tk.Label(row, text="Peringatan sebelum kedaluwarsa (hari)", font=F(9), fg=T.MUTED, bg=T.CARD).pack(side="right")
        rows = st.lot_rows()
        wrap, self.ltree = make_tree(c, [("id", "ID", 80, "center"), ("kode", "Kode", 70, "center"), ("nama", "Barang", 230, "w"),
                                         ("batch", "Batch", 110, "w"), ("exp", "Kedaluwarsa", 100, "center"),
                                         ("sisa", "Sisa hari", 80, "e"), ("qty", "Jumlah", 70, "e"), ("status", "Status", 80, "center")],
                                     height=max(5, min(12, len(rows) + 1)))
        wrap.pack(fill="x", padx=px(18), pady=(0, px(16)))
        for r in rows:
            tag = ""
            if r["status"] == "Aktif" and r["sisa_hari"] is not None:
                tag = "habis" if r["sisa_hari"] < 0 else ("tipis" if r["sisa_hari"] <= warn else "")
            elif r["status"] != "Aktif":
                tag = "nonaktif"
            self.ltree.insert("", "end", iid=r["id"], tags=(tag,) if tag else (), values=(
                r["id"], r["kode"], r["nama"], r["batch"], r["expired"], "-" if r["sisa_hari"] is None else r["sisa_hari"],
                num(r["qty"]), r["status"]))
        zebra(self.ltree)

    def save_warn(self):
        self.store.settings["expired_warn_days"] = clamp(parse_int(self.warn_var.get()) or 14, 1, 365)
        self.store.save()
        self.render_tab()

    def sel_lot(self):
        sel = self.ltree.selection()
        if not sel:
            Toast.show(self, "Pilih batch dulu", "warn")
            return None
        return sel[0]

    def discard(self):
        lid = self.sel_lot()
        if not lid or not messagebox.askyesno("Buang batch", "Catat sisa batch sebagai barang keluar (kedaluwarsa)?", parent=self):
            return
        try:
            qty = self.store.discard_lot(lid, self.app.user)
        except ValueError as exc:
            Toast.show(self, str(exc), "error", ms=4500)
            return
        self.app.update_alerts()
        Toast.show(self, f"{num(qty)} unit dicatat keluar (kedaluwarsa)", "success")
        self.render_tab()

    def close(self):
        lid = self.sel_lot()
        if lid:
            self.store.close_lot(lid, self.app.user)
            self.render_tab()

    # --- target
    def tab_target(self):
        st = self.store
        pr = st.sales_progress()
        c = self.card("Target penjualan", "Dihitung dari transaksi keluar berketerangan Penjualan (jumlah x harga per unit)")
        for label, now, target in (("Hari ini", pr["hari"], pr["target_hari"]), ("Pekan ini (Senin - hari ini)", pr["minggu"], pr["target_minggu"])):
            row = tk.Frame(c, bg=T.CARD)
            row.pack(fill="x", padx=px(18), pady=px(6))
            ratio = safe_div(now, target)
            tk.Label(row, text=label, font=F(10, "bold"), fg=T.TEXT, bg=T.CARD, width=26, anchor="w").pack(side="left")
            bar = progress_bar(row, ratio, T.SUCCESS if ratio >= 1 else T.PRIMARY)
            bar.pack(side="left", fill="x", expand=True, padx=px(10))
            txt = f"{rp(now)} / {rp(target)}  ({pct(ratio * 100)})" if target else f"{rp(now)}  (target belum diatur)"
            tk.Label(row, text=txt, font=F(10, "bold"), fg=T.TEXT, bg=T.CARD, width=36, anchor="e").pack(side="right")
        form = tk.Frame(c, bg=T.CARD)
        form.pack(fill="x", padx=px(18), pady=(px(10), px(16)))
        self.th, self.tw = tk.StringVar(value=str(pr["target_hari"])), tk.StringVar(value=str(pr["target_minggu"]))
        for i, (label, var) in enumerate((("Target harian (Rp)", self.th), ("Target mingguan (Rp)", self.tw))):
            tk.Label(form, text=label, font=F(10), fg=T.TEXT, bg=T.CARD).grid(row=0, column=i * 2, padx=(0, px(6)))
            styled_entry(form, var, width=14, justify="right").grid(row=0, column=i * 2 + 1, ipady=px(5), padx=(0, px(18)))
        RoundButton(form, "Simpan target", self.save_target, padx=14, pady=7).grid(row=0, column=4)
        chart = ChartCard(self.scroll.inner, "Penjualan harian", "14 hari terakhir (Rp)  •  Garis putus-putus = target harian", height=260)
        chart.pack(fill="x", padx=px(22), pady=px(8))
        chart.render(lambda fig: self.draw_sales(fig, pr["target_hari"]))

    def draw_sales(self, fig, target):
        ax = fig.add_subplot(111)
        style_axes(ax)
        end = dt.date.today()
        days = [end - dt.timedelta(days=i) for i in range(13, -1, -1)]
        ser = self.store.sales_series(days[0], end)
        vals = [ser.get(d, 0) for d in days]
        ax.bar(range(14), vals, color=T.PRIMARY, zorder=2)
        if target:
            ax.axhline(target, color=T.DANGER, linestyle="--", linewidth=1.2)
        ax.set_xticks(range(14))
        ax.set_xticklabels([f"{d.day} {BULAN_PENDEK[d.month - 1]}" for d in days], fontsize=7, rotation=45)
        ax.yaxis.set_major_formatter(lambda v, _: rp_short(v))
        ax.grid(axis="y", color=T.BORDER, zorder=0)

    def save_target(self):
        s = self.store.settings
        s["target_harian_rp"], s["target_mingguan_rp"] = parse_int(self.th.get()), parse_int(self.tw.get())
        self.store.log_event(self.app.user, "Ubah target penjualan", f"{s['target_harian_rp']}/{s['target_mingguan_rp']}")
        self.store.save()
        Toast.show(self, "Target disimpan", "success")
        self.render_tab()

    # --- riwayat harga
    def tab_price(self):
        st = self.store
        c = self.card("Riwayat harga jual & HPP", "Tercatat otomatis setiap harga atau HPP barang diubah. Transaksi lama tetap memakai harga saat kejadian.")
        pick = tk.StringVar(value="Semua barang")
        row = tk.Frame(c, bg=T.CARD)
        row.pack(fill="x", padx=px(18), pady=(0, px(8)))
        combo = styled_combo(row, ["Semua barang"] + st.product_choices(active_only=False), pick, 44)
        combo.pack(side="left", ipady=px(2))
        wrap, tree = make_tree(c, [("waktu", "Waktu", 140, "center"), ("kode", "Kode", 70, "center"), ("nama", "Barang", 220, "w"),
                                   ("harga", "Harga jual", 150, "e"), ("hpp", "HPP", 150, "e"), ("margin", "Margin baru", 90, "e"),
                                   ("user", "Petugas", 80, "center")], height=10)
        wrap.pack(fill="x", padx=px(18), pady=(0, px(16)))

        def fill(*_):
            tree.delete(*tree.get_children())
            kode = None if pick.get() == "Semua barang" else Store.kode_from_choice(pick.get())
            hist = [h for h in reversed(getattr(st, "price_history", [])) if not kode or h["kode"] == kode]
            for i, h in enumerate(hist):
                nama = st.products[h["kode"]]["nama"] if h["kode"] in st.products else h["kode"]
                m = safe_div(h["harga_baru"] - h["hpp_baru"], h["harga_baru"]) * 100
                tree.insert("", "end", iid=str(i), values=(h["waktu"], h["kode"], nama, f"{rp(h['harga_lama'])} → {rp(h['harga_baru'])}",
                                                           f"{rp(h['hpp_lama'])} → {rp(h['hpp_baru'])}", pct(m), h["user"]))
            zebra(tree)

        combo.bind("<<ComboboxSelected>>", fill)
        fill()

    # --- serah terima
    def tab_shift(self):
        st = self.store
        c = self.card("Catatan serah terima shift", "Ringkasan transaksi hari ini ditambahkan otomatis ke setiap catatan")
        form = tk.Frame(c, bg=T.CARD)
        form.pack(fill="x", padx=px(18))
        self.shift_var = tk.StringVar(value="Pagi")
        Segmented(form, ["Pagi", "Siang", "Malam"], self.shift_var, padx=16, pady=5).pack(anchor="w", pady=(0, px(8)))
        self.note_box = tk.Text(form, height=5, font=F(10), bd=1, relief="solid", bg=T.INPUT, fg=T.TEXT, insertbackground=T.TEXT, wrap="word")
        self.note_box.pack(fill="x")
        RoundButton(c, "Simpan catatan", self.save_note, padx=14, pady=7).pack(anchor="e", padx=px(18), pady=px(8))
        notes = list(reversed(getattr(st, "shift_notes", [])))
        wrap, self.ntree = make_tree(c, [("waktu", "Waktu", 140, "center"), ("shift", "Shift", 70, "center"), ("user", "Petugas", 90, "center"),
                                         ("cat", "Catatan", 520, "w")], height=max(4, min(10, len(notes) + 1)))
        wrap.pack(fill="x", padx=px(18), pady=(0, px(16)))
        self.notes = notes
        for i, n in enumerate(notes):
            self.ntree.insert("", "end", iid=str(i), values=(n["waktu"], n["shift"], n["user"], trunc(n["catatan"].replace("\n", " "), 90)))
        zebra(self.ntree)
        self.ntree.bind("<Double-1>", lambda e: self.show_note())

    def save_note(self):
        try:
            self.store.add_shift_note(self.shift_var.get(), self.note_box.get("1.0", "end"), self.app.user)
        except ValueError as exc:
            Toast.show(self, str(exc), "error")
            return
        Toast.show(self, "Catatan serah terima disimpan", "success")
        self.render_tab()

    def show_note(self):
        sel = self.ntree.selection()
        if sel:
            n = self.notes[int(sel[0])]
            TextViewer(self, "Serah terima shift", f"{n['waktu']}  •  Shift {n['shift']}  •  {n['user']}\n{'-' * 60}\n{n['catatan']}\n{'-' * 60}\n{n['ringkasan']}",
                       "serah_terima.txt", width=640, height=480)

    # --- label
    def tab_label(self):
        st = self.store
        c = self.card("Label barang & rak", "Pratinjau teks siap cetak; gunakan tombol Cetak atau Simpan pada pratinjau")
        self.lpick = tk.StringVar()
        row = tk.Frame(c, bg=T.CARD)
        row.pack(fill="x", padx=px(18), pady=(0, px(16)))
        SearchCombo(row, st.product_choices(), textvariable=self.lpick, width=46).pack(side="left", ipady=px(3))
        RoundButton(row, "Pratinjau label barang", self.one, padx=14, pady=7).pack(side="left", padx=px(8))
        RoundButton(row, "Pratinjau semua label", self.all, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=14, pady=7).pack(side="left")

    def one(self):
        kode = Store.kode_from_choice(self.lpick.get())
        p = self.store.products.get(kode)
        if not p:
            Toast.show(self, "Pilih barang dari daftar", "warn")
            return
        TextViewer(self, "Label barang", label_text(p, self.store), f"label_{kode}.txt", kode, width=480, height=420)

    def all(self):
        ps = self.store.sorted_products(active_only=True)
        if not ps:
            Toast.show(self, "Belum ada barang aktif", "warn")
            return
        TextViewer(self, "Semua label", "\n\n".join(label_text(p, self.store) for p in ps), "label_semua.txt", width=480, height=640)

    def on_show(self):
        self.render_tab()


App.PAGE_CLASSES["alat"] = AlatPage
App.NAV.insert(10, ("alat", "🧰", "Alat bantu", ""))


# ---------- Onboarding ----------
class OnboardingDialog(Modal):
    STEPS = [("Selamat datang di Sakinah Mart", "Aplikasi ini mencatat stok awal, barang masuk, barang keluar, dan saldo otomatis. "
                                                "Empat langkah singkat berikut membantu Anda mulai.", None),
             ("1. Isi info usaha & tanggal observasi", "Buka Pengaturan lalu isi nama usaha dan tanggal mulai observasi (Hari ke-1).", "pengaturan"),
             ("2. Lengkapi data barang", "Periksa kode, satuan, stok awal, stok minimum, dan harga setiap barang. Stok awal dicatat satu kali.", "barang"),
             ("3. Catat transaksi pertama", "Pilih barang, tentukan jumlah, lalu Simpan (F9). Salah catat? Tekan Ctrl+Z untuk mengurungkan.", "transaksi")]

    def __init__(self, master, app):
        super().__init__(master, "Panduan awal", 560, 380, "Dapat dibuka kembali lewat Command Palette (Ctrl+K)")
        self.app, self.i = app, 0
        self.title_lbl = tk.Label(self.body, font=F(14, "bold"), fg=T.TEXT, bg=T.CARD, anchor="w")
        self.title_lbl.pack(fill="x")
        self.text_lbl = tk.Label(self.body, font=F(10), fg=T.MUTED, bg=T.CARD, anchor="nw", justify="left", wraplength=px(500))
        self.text_lbl.pack(fill="x", pady=px(10))
        self.open_btn = RoundButton(self.body, "Buka halaman ini", self.open_page, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=14, pady=7)
        bar = self.actions_bar()
        RoundButton(bar, "Lewati", self.finish, bg=T.PRIMARY_SOFT, fg=T.TEXT).pack(side="left")
        self.next_btn = RoundButton(bar, "Berikutnya", self.next)
        self.next_btn.pack(side="right")
        RoundButton(bar, "Sebelumnya", self.prev, bg=T.PRIMARY_SOFT, fg=T.TEXT).pack(side="right", padx=px(6))
        self.protocol("WM_DELETE_WINDOW", self.finish)
        self.render()
        self.present()

    def render(self):
        title, text, page = self.STEPS[self.i]
        self.title_lbl.configure(text=title)
        self.text_lbl.configure(text=text)
        self.open_btn.pack_forget()
        if page:
            self.open_btn.pack(anchor="w")
        self.next_btn.set_text("Selesai" if self.i == len(self.STEPS) - 1 else "Berikutnya")

    def open_page(self):
        self.app.go(self.STEPS[self.i][2])

    def prev(self):
        self.i = max(0, self.i - 1)
        self.render()

    def next(self):
        if self.i >= len(self.STEPS) - 1:
            self.finish()
        else:
            self.i += 1
            self.render()

    def finish(self):
        self.app.store.settings["onboarding_selesai"] = True
        self.app.store.save()
        self.destroy()


CHEATSHEET = """PINTASAN KEYBOARD
  Ctrl+K      Command Palette (cari halaman, barang, transaksi, aksi)
  Ctrl+Z      Urungkan transaksi yang baru disimpan
  F1 - F8     Pindah halaman        F9   Simpan transaksi
  Ctrl+F      Cari                  Ctrl+N  Tambah data baru
  Ctrl+E      Ekspor CSV            F11  Layar penuh
  ?           Lembar contekan ini
"""


def show_cheatsheet(app):
    if app.shell:
        TextViewer(app.root, "Pintasan keyboard", CHEATSHEET, "pintasan.txt", width=560, height=380)


# ---------- integrasi palet, notifikasi, bantuan ----------
_orig_catalog = Palette.catalog


def _catalog(self):
    a = self.app
    return _orig_catalog(self) + [
        ("↩  Urungkan transaksi terakhir (Ctrl+Z)", lambda: undo_last(a)),
        ("📄  Ekspor laporan PDF", lambda: PdfDialog(a.root, a)),
        ("🩺  Periksa kesehatan data", lambda: (a.go("alat"), a.pages["alat"].tab_var.set("Kesehatan data"), a.pages["alat"].render_tab())),
        ("🔔  Buka notifikasi", lambda: show_notifications(a)),
        ("🧭  Panduan awal", lambda: OnboardingDialog(a.root, a)),
        ("⌨  Pintasan keyboard", lambda: show_cheatsheet(a))]


Palette.catalog = _catalog
_orig_notifications = notifications


def notifications(app):
    out = _orig_notifications(app)
    st = app.store
    warn = int(st.settings.get("expired_warn_days", 14))
    for r in st.lot_rows(active_only=True):
        if r["sisa_hari"] is not None and r["sisa_hari"] <= warn:
            msg = "SUDAH kedaluwarsa" if r["sisa_hari"] < 0 else f"kedaluwarsa {r['sisa_hari']} hari lagi"
            out.append((T.DANGER if r["sisa_hari"] < 0 else T.WARN, "alat", f"{r['nama']} batch {r['batch']}: {msg}"))
    errs = sum(1 for x in st.health_check() if x[0] == "Error")
    if errs:
        out.append((T.DANGER, "alat", f"Pemeriksaan data menemukan {errs} error"))
    pr = st.sales_progress()
    if pr["target_hari"] and pr["hari"] >= pr["target_hari"]:
        out.append((T.SUCCESS, "alat", "Target penjualan harian tercapai"))
    return out


HELP_SECTIONS.append(("Fitur tambahan (v2)", [
    "Ctrl+K membuka Command Palette; Ctrl+Z mengurungkan transaksi yang baru disimpan (hanya bila saldo tetap aman).",
    "Alat bantu > Kesehatan data memeriksa saldo negatif, nama ganda, harga nol, batch kedaluwarsa, dan sandi bawaan.",
    "Alat bantu > Kedaluwarsa mencatat batch; 'Buang sisa batch' membuat transaksi Keluar 'Kedaluwarsa'.",
    "Riwayat harga/HPP tercatat otomatis setiap harga barang diubah. Target penjualan diatur pada tab Target.",
    "Laporan PDF membutuhkan paket reportlab (pip install reportlab). Tema terang/gelap diganti dari bilah atas."]))



# ==============================================================================
# TAHAP 7 — INTEGRASI BATCH FEFO/FIFO (kompatibel dengan data JSON lama)
# Batch aktif memiliki saldo tersisa; penjualan mengalokasikan batch secara
# deterministik, menolak batch kedaluwarsa, dan pembatalan transaksi memulihkan
# alokasi. Data batch lama dimigrasikan secara lazy tanpa menghapus field lama.
# ==============================================================================

def _batch_ensure_remaining(lot):
    if "qty_awal" not in lot:
        lot["qty_awal"] = int(lot.get("qty", 0) or 0)
    if "qty_sisa" not in lot:
        lot["qty_sisa"] = int(lot.get("qty", 0) or 0)
    lot["qty_awal"] = max(0, int(lot.get("qty_awal", 0) or 0))
    lot["qty_sisa"] = max(0, int(lot.get("qty_sisa", 0) or 0))
    return lot


def _batch_active_for(self, kode, allow_expired=False):
    _ensure_ext(self)
    today = dt.date.today()
    out = []
    for lot in self.lots:
        if lot.get("kode") != kode or lot.get("status") != "Aktif":
            continue
        _batch_ensure_remaining(lot)
        if lot["qty_sisa"] <= 0:
            continue
        exp = parse_date(lot.get("expired", ""))
        if not exp:
            continue
        if not allow_expired and exp < today:
            continue
        out.append(lot)
    return out


def _batch_plan(self, kode, qty, strategy=None, tanggal=None):
    """Rencana alokasi batch tanpa mengubah data; FEFO default, FIFO opsional."""
    qty = int(qty)
    if qty <= 0:
        raise ValueError("Jumlah alokasi batch harus lebih dari 0.")
    strategy = (strategy or self.settings.get("batch_strategy", "FEFO")).upper()
    if strategy not in ("FEFO", "FIFO"):
        strategy = "FEFO"
    rows = _batch_active_for(self, kode, allow_expired=False)
    if strategy == "FEFO":
        rows.sort(key=lambda x: (x.get("expired", "9999-12-31"), x.get("dibuat", ""), x.get("id", "")))
    else:
        rows.sort(key=lambda x: (x.get("dibuat", ""), x.get("id", "")))
    # Jika produk telah menggunakan pelacakan batch, penjualan harus seluruhnya
    # dapat ditelusuri ke batch. Produk tanpa batch tetap kompatibel dengan data lama.
    tracked = any(x.get("kode") == kode for x in self.lots)
    if not tracked:
        return []
    available = sum(int(x["qty_sisa"]) for x in rows)
    if available < qty:
        expired_qty = sum(int(_batch_ensure_remaining(x)["qty_sisa"]) for x in self.lots
                          if x.get("kode") == kode and x.get("status") == "Aktif"
                          and parse_date(x.get("expired", "")) and parse_date(x["expired"]) < dt.date.today())
        detail = "; batch aktif tidak kedaluwarsa tidak cukup"
        if expired_qty:
            detail += f" (ada {expired_qty} unit pada batch kedaluwarsa yang tidak boleh dijual)"
        raise StockError(f"Saldo batch untuk {self.products.get(kode, {}).get('nama', kode)} tidak cukup: "
                         f"tersedia {available}, dibutuhkan {qty}{detail}.")
    plan, remain = [], qty
    for lot in rows:
        take = min(remain, int(lot["qty_sisa"]))
        if take:
            plan.append({"lot_id": lot["id"], "batch": lot.get("batch", ""), "qty": take,
                         "expired": lot.get("expired", "")})
            remain -= take
        if remain == 0:
            break
    return plan


def _batch_report(self, kode=None):
    """Ringkasan stok batch untuk dashboard/laporan dan pemeriksaan rekonsiliasi."""
    today = dt.date.today()
    rows = []
    for lot in self.lot_rows():
        if kode and lot.get("kode") != kode:
            continue
        _batch_ensure_remaining(lot)
        exp = parse_date(lot.get("expired", ""))
        remaining = int(lot.get("qty_sisa", 0))
        if lot.get("status") != "Aktif":
            status = lot.get("status", "Nonaktif")
        elif remaining <= 0:
            status = "Habis"
        elif exp and exp < today:
            status = "Kedaluwarsa"
        elif exp and (exp - today).days <= int(self.settings.get("expired_warn_days", 14)):
            status = "Segera kedaluwarsa"
        else:
            status = "Aman"
        rows.append({**lot, "qty_awal": int(lot.get("qty_awal", lot.get("qty", 0))),
                     "qty_sisa": remaining, "status_batch": status})
    return rows


Store.batch_active_for = _batch_active_for
Store.batch_plan = _batch_plan
Store.batch_report = _batch_report

_orig_add_lot_fefo = Store.add_lot

def _add_lot_fefo(self, kode, batch, expired, qty, user=""):
    # Nomor batch harus unik per barang agar riwayat mudah diaudit.
    _ensure_ext(self)
    batch_key = str(batch or "").strip().casefold()
    if any(x.get("kode") == kode and str(x.get("batch", "")).strip().casefold() == batch_key
           for x in self.lots):
        raise ValueError("Nomor batch sudah pernah digunakan untuk barang ini.")
    lot = _orig_add_lot_fefo(self, kode, batch, expired, qty, user)
    lot["qty_awal"] = int(qty)
    lot["qty_sisa"] = int(qty)
    lot["metode_alokasi"] = self.settings.get("batch_strategy", "FEFO")
    self.save()
    return lot

Store.add_lot = _add_lot_fefo

_orig_add_transactions_fefo = Store.add_transactions

def _add_transactions_fefo(self, lines, tanggal, jenis, alasan, catatan="", supplier="", user="",
                           ref="", demo=False, persist=True, check=True, waktu=None, silent=False):
    # Alokasi hanya untuk transaksi penjualan. Transaksi keluar lain (rusak,
    # kedaluwarsa, koreksi) mempertahankan alur lama dan wajib melalui prosedurnya.
    plans_by_line = []
    if jenis == "Keluar" and str(alasan).strip().casefold() in ("penjualan", "penjualan produk"):
        per = {}
        for line in lines:
            kode, qty = line["kode"], int(line["jumlah"])
            per[kode] = per.get(kode, 0) + qty
        for kode, qty in per.items():
            plan = self.batch_plan(kode, qty)
            if plan:
                plans_by_line.append((kode, plan))
    # Validasi dan rencana telah selesai sebelum mutasi transaksi.
    before_lots = copy.deepcopy(getattr(self, "lots", []))
    before_tx_count = len(self.transactions)
    try:
        created = _orig_add_transactions_fefo(self, lines, tanggal, jenis, alasan, catatan,
            supplier, user, ref, demo, persist=False, check=check, waktu=waktu, silent=silent)
        alloc_by_code = {k: plan for k, plan in plans_by_line}
        for trx in created:
            plan = alloc_by_code.get(trx["kode"])
            if not plan:
                continue
            # Transaksi dapat memiliki beberapa baris untuk kode sama; konsumsi
            # dibagi berurutan berdasarkan saldo rencana agar tidak mengurangi dua kali.
            left = int(trx["jumlah"])
            allocations = []
            for item in plan:
                lot = self.find_lot(item["lot_id"])
                if not lot:
                    raise ValueError("Batch berubah saat transaksi diproses; transaksi dibatalkan.")
                _batch_ensure_remaining(lot)
                take = min(left, int(lot["qty_sisa"]))
                if take:
                    lot["qty_sisa"] -= take
                    allocations.append({"lot_id": lot["id"], "batch": lot.get("batch", ""), "qty": take,
                                        "expired": lot.get("expired", "")})
                    left -= take
                if left <= 0:
                    break
            if left:
                raise StockError("Saldo batch berubah; penjualan tidak dapat dialokasikan penuh.")
            trx["batch_allocations"] = allocations
            trx["batch_strategy"] = self.settings.get("batch_strategy", "FEFO")
        self._dirty = True
        if persist:
            self.save()
        return created
    except Exception:
        self.lots = before_lots
        del self.transactions[before_tx_count:]
        self._dirty = True
        raise

Store.add_transactions = _add_transactions_fefo

_orig_void_transaction_fefo = Store.void_transaction

def _void_transaction_fefo(self, trx_id, user="", alasan=""):
    trx = self.find_transaction(trx_id)
    allocations = copy.deepcopy(trx.get("batch_allocations", [])) if trx else []
    result = _orig_void_transaction_fefo(self, trx_id, user, alasan)
    if result and result[0] and allocations:
        for allocation in allocations:
            lot = self.find_lot(allocation.get("lot_id"))
            if lot:
                _batch_ensure_remaining(lot)
                lot["qty_sisa"] += int(allocation.get("qty", 0))
        trx["batch_allocations_dikembalikan"] = True
        self.log_event(user, "Pulihkan alokasi batch", f"{trx_id}: {len(allocations)} alokasi")
        self.save()
    return result

Store.void_transaction = _void_transaction_fefo

# Perluas pemeriksaan kesehatan data dengan rekonsiliasi saldo batch.
_orig_health_check_fefo = Store.health_check

def _health_check_fefo(self):
    out = _orig_health_check_fefo(self)
    seen = set()
    for lot in getattr(self, "lots", []):
        _batch_ensure_remaining(lot)
        key = (lot.get("kode"), str(lot.get("batch", "")).strip().casefold())
        if key in seen:
            out.append(("Error", "Nomor batch ganda", f"{lot.get('kode')} / {lot.get('batch')}", "alat"))
        seen.add(key)
        if lot.get("qty_sisa", 0) < 0 or lot.get("qty_sisa", 0) > lot.get("qty_awal", 0):
            out.append(("Error", "Saldo batch tidak valid",
                        f"{lot.get('id')}: sisa {lot.get('qty_sisa')} dari awal {lot.get('qty_awal')}", "alat"))
    return out

Store.health_check = _health_check_fefo



_orig_discard_lot_fefo = Store.discard_lot

def _discard_lot_fefo(self, lot_id, user=""):
    lot = self.find_lot(lot_id)
    if not lot or lot.get("status") != "Aktif":
        raise ValueError("Batch tidak ditemukan atau sudah selesai.")
    _batch_ensure_remaining(lot)
    qty = int(lot.get("qty_sisa", 0))
    if qty <= 0:
        raise StockError("Saldo batch sudah 0, tidak ada yang bisa dibuang.")
    if qty > self.stock_of(lot["kode"]):
        raise StockError("Saldo batch melebihi saldo stok buku besar; jalankan pemeriksaan data dahulu.")
    self.add_transactions([{"kode": lot["kode"], "jumlah": qty}], today_iso(), "Keluar", "Kedaluwarsa",
                          catatan=f"Batch {lot['batch']} ({lot_id})", user=user, ref=lot_id)
    lot["status"], lot["dibuang"], lot["qty_sisa"] = "Dibuang", qty, 0
    self.log_event(user, "Buang batch", f"{lot_id}: {qty} unit")
    self.save()
    return qty

Store.discard_lot = _discard_lot_fefo


def main():
    pref = "terang"
    try:
        with open(DATA_FILE, "r", encoding="utf-8") as fh:
            pref = json.load(fh).get("settings", {}).get("tema", "terang")
    except (OSError, ValueError):
        pass
    apply_palette(pref == "gelap")
    root = tk.Tk()
    app = App(root)
    for seq in ("<Control-k>", "<Control-K>"):
        root.bind(seq, lambda e: open_palette(app))
    for seq in ("<Control-z>", "<Control-Z>"):
        root.bind(seq, lambda e: undo_last(app))
    root.bind("<question>", lambda e: show_cheatsheet(app) if e.widget.winfo_class() not in ("Entry", "Text", "TCombobox") else None)
    root.mainloop()


# Startup dipindahkan ke bagian paling akhir agar seluruh modul tambahan
# dan lapisan UI dimuat sebelum aplikasi dijalankan.



# ==============================================================================
# TAHAP 8 — PUSAT KENDALI BATCH, FEFO/FIFO, REKONSILIASI, RECALL & AUDIT
# Modul tambahan ini mempertahankan API lama dan menambahkan layanan operasional
# yang bisa dipakai UI, laporan, impor/ekspor, dan pengujian otomatis.
# ==============================================================================

BATCH_STATUS_ACTIVE = "Aktif"
BATCH_STATUS_QUARANTINE = "Karantina"
BATCH_STATUS_RECALLED = "Recall"
BATCH_STATUS_CLOSED = "Selesai"
BATCH_STATUS_DISCARDED = "Dibuang"
BATCH_STATUSES = (BATCH_STATUS_ACTIVE, BATCH_STATUS_QUARANTINE,
                  BATCH_STATUS_RECALLED, BATCH_STATUS_CLOSED,
                  BATCH_STATUS_DISCARDED)


class BatchValidationError(ValueError):
    """Kesalahan validasi operasional batch."""


class BatchIntegrityError(StockError):
    """Saldo stok dan rincian batch tidak konsisten."""


def _batch_date_key(lot):
    d = parse_date(lot.get("expired", ""))
    return (d or dt.date.max, str(lot.get("dibuat", "")), str(lot.get("id", "")))


def _batch_remaining(lot):
    if "qty_sisa" in lot:
        return int(lot.get("qty_sisa", 0))
    if "qty_awal" in lot:
        return max(0, int(lot.get("qty_awal", 0)) - int(lot.get("qty_terpakai", 0)))
    return max(0, int(lot.get("qty", 0)) - int(lot.get("dibuang", 0)))


def _batch_strategy(self):
    value = str(self.settings.get("batch_strategy", "FEFO")).upper()
    return value if value in ("FEFO", "FIFO") else "FEFO"


def _batch_rows_for_strategy(self, kode, strategy=None, include_expired=False):
    _ensure_ext(self)
    strategy = str(strategy or _batch_strategy(self)).upper()
    if strategy not in ("FEFO", "FIFO"):
        raise BatchValidationError("Metode harus FEFO atau FIFO.")
    today = dt.date.today()
    rows = []
    for lot in self.lots:
        if lot.get("kode") != kode:
            continue
        if lot.get("status", "Aktif") != BATCH_STATUS_ACTIVE:
            continue
        qty = _batch_remaining(lot)
        if qty <= 0:
            continue
        exp = parse_date(lot.get("expired", ""))
        if not include_expired and exp and exp < today:
            continue
        row = dict(lot)
        row["qty_sisa"] = qty
        row["expired_date"] = exp
        rows.append(row)
    if strategy == "FEFO":
        rows.sort(key=lambda r: (r["expired_date"] or dt.date.max,
                                str(r.get("dibuat", "")), str(r.get("id", ""))))
    else:
        rows.sort(key=lambda r: (str(r.get("dibuat", "")), str(r.get("id", ""))))
    return rows


def _batch_set_strategy(self, strategy, user=""):
    strategy = str(strategy).strip().upper()
    if strategy not in ("FEFO", "FIFO"):
        raise BatchValidationError("Pilih FEFO atau FIFO.")
    old = _batch_strategy(self)
    self.settings["batch_strategy"] = strategy
    self.log_event(user, "Ubah metode alokasi batch", f"{old} -> {strategy}")
    self.save()
    return strategy


def _batch_lot_value(self, lot, cost_basis="hpp"):
    product = self.products.get(lot.get("kode"), {})
    cost = int(lot.get("hpp_satuan", product.get("hpp", 0)) or 0)
    if cost_basis == "harga":
        cost = int(lot.get("harga_satuan", product.get("harga", 0)) or 0)
    return _batch_remaining(lot) * cost


def _batch_expiry_dashboard(self, as_of=None, warning_days=None):
    _ensure_ext(self)
    as_of = as_of or dt.date.today()
    warning_days = int(warning_days if warning_days is not None
                       else self.settings.get("expired_warn_days", 14))
    if warning_days < 0:
        raise BatchValidationError("Hari peringatan tidak boleh negatif.")
    buckets = {"expired": [], "today": [], "7_days": [], "warning": [], "safe": []}
    for lot in self.lot_rows(active_only=True):
        qty = _batch_remaining(lot)
        if qty <= 0:
            continue
        exp = parse_date(lot.get("expired", ""))
        if not exp:
            buckets["warning"].append({**lot, "label_status": "Tanggal tidak valid"})
            continue
        delta = (exp - as_of).days
        row = {**lot, "qty_sisa": qty, "sisa_hari": delta}
        if delta < 0:
            row["label_status"] = "Kedaluwarsa"
            buckets["expired"].append(row)
        elif delta == 0:
            row["label_status"] = "Kedaluwarsa hari ini"
            buckets["today"].append(row)
        elif delta <= 7:
            row["label_status"] = "≤ 7 hari"
            buckets["7_days"].append(row)
        elif delta <= warning_days:
            row["label_status"] = "Dalam ambang peringatan"
            buckets["warning"].append(row)
        else:
            row["label_status"] = "Aman"
            buckets["safe"].append(row)
    for key in buckets:
        buckets[key].sort(key=lambda r: (r.get("sisa_hari", 999999), r.get("kode", "")))
    return buckets


def _batch_quarantine(self, lot_id, reason, user=""):
    lot = self.find_lot(lot_id)
    if not lot:
        raise BatchValidationError("Batch tidak ditemukan.")
    if lot.get("status", "Aktif") != BATCH_STATUS_ACTIVE:
        raise BatchValidationError("Hanya batch aktif yang bisa dikarantina.")
    reason = str(reason or "").strip()
    if not reason:
        raise BatchValidationError("Alasan karantina wajib diisi.")
    lot["status"] = BATCH_STATUS_QUARANTINE
    lot["karantina"] = {"waktu": now_str(), "user": user, "alasan": reason}
    self.log_event(user, "Karantina batch", f"{lot_id}: {reason}")
    self.save()
    return lot


def _batch_release_quarantine(self, lot_id, reason, user=""):
    lot = self.find_lot(lot_id)
    if not lot or lot.get("status") != BATCH_STATUS_QUARANTINE:
        raise BatchValidationError("Batch tidak berada dalam status karantina.")
    reason = str(reason or "").strip()
    if not reason:
        raise BatchValidationError("Alasan pelepasan karantina wajib diisi.")
    exp = parse_date(lot.get("expired", ""))
    if exp and exp < dt.date.today():
        raise BatchValidationError("Batch kedaluwarsa tidak dapat diaktifkan kembali.")
    lot["status"] = BATCH_STATUS_ACTIVE
    lot["pelepasan_karantina"] = {"waktu": now_str(), "user": user, "alasan": reason}
    self.log_event(user, "Lepas karantina batch", f"{lot_id}: {reason}")
    self.save()
    return lot


def _batch_recall(self, lot_id, reason, user=""):
    lot = self.find_lot(lot_id)
    if not lot:
        raise BatchValidationError("Batch tidak ditemukan.")
    if lot.get("status") not in (BATCH_STATUS_ACTIVE, BATCH_STATUS_QUARANTINE):
        raise BatchValidationError("Status batch tidak memungkinkan recall.")
    reason = str(reason or "").strip()
    if not reason:
        raise BatchValidationError("Alasan recall wajib diisi.")
    lot["status"] = BATCH_STATUS_RECALLED
    lot["recall"] = {"waktu": now_str(), "user": user, "alasan": reason,
                     "qty_saat_recall": _batch_remaining(lot)}
    self.log_event(user, "Recall batch", f"{lot_id}: {reason}")
    self.save()
    return lot


def _batch_recall_report(self, lot_id):
    lot = self.find_lot(lot_id)
    if not lot:
        raise BatchValidationError("Batch tidak ditemukan.")
    sold = []
    for trx in self.transactions:
        if trx.get("status") != "Aktif":
            continue
        for allocation in trx.get("batch_allocations", []):
            if allocation.get("lot_id") == lot_id:
                sold.append({"trx_id": trx.get("id"), "tanggal": trx.get("tanggal"),
                             "waktu": trx.get("waktu"), "kode": trx.get("kode"),
                             "nama": trx.get("nama"), "qty": int(allocation.get("qty", 0)),
                             "user": trx.get("user", ""), "ref": trx.get("ref", "")})
    return {"lot": dict(lot), "remaining": _batch_remaining(lot),
            "sold_allocations": sold, "sold_qty": sum(x["qty"] for x in sold),
            "recall": dict(lot.get("recall", {}))}


def _batch_expiry_value_report(self, as_of=None):
    as_of = as_of or dt.date.today()
    groups = defaultdict(lambda: {"qty": 0, "nilai_hpp": 0, "lot_count": 0})
    for lot in self.lot_rows(active_only=True):
        qty = _batch_remaining(lot)
        if qty <= 0:
            continue
        exp = parse_date(lot.get("expired", ""))
        group = "Tanpa tanggal"
        if exp:
            delta = (exp - as_of).days
            group = ("Kedaluwarsa" if delta < 0 else "Hari ini" if delta == 0
                     else "1-7 hari" if delta <= 7
                     else "8-14 hari" if delta <= 14
                     else "15-30 hari" if delta <= 30 else ">30 hari")
        p = self.products.get(lot.get("kode"), {})
        groups[group]["qty"] += qty
        groups[group]["nilai_hpp"] += qty * int(lot.get("hpp_satuan", p.get("hpp", 0)) or 0)
        groups[group]["lot_count"] += 1
    order = ["Kedaluwarsa", "Hari ini", "1-7 hari", "8-14 hari", "15-30 hari", ">30 hari", "Tanpa tanggal"]
    return [{"kelompok": k, **groups[k]} for k in order if k in groups]


def _batch_traceability(self, kode=None, batch_query=None, start=None, end=None):
    """Riwayat lot: penerimaan, alokasi keluar, recall, karantina, dan status."""
    _ensure_ext(self)
    start_iso = start.isoformat() if isinstance(start, dt.date) else (str(start or "")[:10])
    end_iso = end.isoformat() if isinstance(end, dt.date) else (str(end or "9999-12-31")[:10])
    q = str(batch_query or "").casefold().strip()
    result = []
    for lot in self.lots:
        if kode and lot.get("kode") != kode:
            continue
        if q and q not in str(lot.get("batch", "")).casefold() and q not in str(lot.get("id", "")).casefold():
            continue
        events = []
        for trx in self.transactions:
            if trx.get("kode") != lot.get("kode") or trx.get("status") != "Aktif":
                continue
            if not (start_iso <= str(trx.get("tanggal", ""))[:10] <= end_iso):
                continue
            for alloc in trx.get("batch_allocations", []):
                if alloc.get("lot_id") == lot.get("id"):
                    events.append({"tanggal": trx.get("tanggal"), "waktu": trx.get("waktu", ""),
                                   "jenis": "Keluar", "qty": int(alloc.get("qty", 0)),
                                   "trx_id": trx.get("id"), "alasan": trx.get("alasan", ""),
                                   "user": trx.get("user", "")})
        created = str(lot.get("dibuat", ""))[:10]
        result.append({"lot": dict(lot), "qty_awal": int(lot.get("qty_awal", lot.get("qty", 0))),
                       "qty_sisa": _batch_remaining(lot), "events": sorted(events, key=lambda x: (x["tanggal"], x["waktu"])),
                       "penerimaan_tanggal": created, "status": lot.get("status", "Aktif")})
    result.sort(key=lambda x: (x["penerimaan_tanggal"], x["lot"].get("id", "")))
    return result


def _batch_reconcile(self, repair=False, user=""):
    """Audit konsistensi buku besar vs jumlah lot yang masih aktif dan berstatus layak jual.

    Perbaikan hanya mengisi hasil audit ke log; tidak mengubah kuantitas transaksi historis
    secara otomatis karena saldo awal produk mungkin belum pernah dipetakan ke batch.
    """
    _ensure_ext(self)
    report = []
    for kode, product in self.products.items():
        ledger_qty = self.stock_of(kode)
        lot_qty = sum(_batch_remaining(x) for x in self.lots
                      if x.get("kode") == kode and x.get("status", "Aktif") == BATCH_STATUS_ACTIVE)
        tracked = any(x.get("kode") == kode for x in self.lots)
        row = {"kode": kode, "nama": product.get("nama", kode), "ledger_qty": ledger_qty,
               "active_lot_qty": lot_qty, "difference": ledger_qty - lot_qty,
               "tracked": tracked, "status": "OK" if not tracked or ledger_qty == lot_qty else "SELISIH"}
        report.append(row)
    if repair:
        # Tidak mengubah saldo secara diam-diam; hanya mencatat hasil dan meminta tindakan eksplisit.
        self.log_event(user, "Audit rekonsiliasi batch",
                       f"{sum(1 for r in report if r['status'] == 'SELISIH')} barang berselisih")
        self.save()
    return report


def _batch_import_csv(self, path, user="", dry_run=True):
    """Validasi seluruh file batch sebelum perubahan apa pun."""
    errors, rows = [], []
    try:
        raw = read_csv_rows(path, {
            "kode": "kode", "kodebarang": "kode", "batch": "batch", "nobatch": "batch",
            "kedaluwarsa": "expired", "tanggalexpired": "expired", "expired": "expired",
            "jumlah": "qty", "qty": "qty", "kuantitas": "qty", "hpp": "hpp_satuan",
            "hppsatuan": "hpp_satuan", "hargasatuan": "harga_satuan",
        })
    except (OSError, UnicodeError, csv.Error) as exc:
        return {"ok": False, "errors": [str(exc)], "rows": 0, "created": 0}
    seen = set()
    for index, row in enumerate(raw, start=2):
        kode = str(row.get("kode", "")).strip().upper()
        batch = str(row.get("batch", "")).strip()
        exp = parse_date(row.get("expired", ""))
        try:
            qty = int(str(row.get("qty", "")).strip())
        except (TypeError, ValueError):
            qty = 0
        key = (kode, batch.casefold())
        problems = []
        if kode not in self.products:
            problems.append("kode barang tidak ditemukan")
        if not batch:
            problems.append("nomor batch kosong")
        if not exp:
            problems.append("tanggal kedaluwarsa tidak valid")
        if qty <= 0:
            problems.append("jumlah harus > 0")
        if key in seen or any(x.get("kode") == kode and str(x.get("batch", "")).casefold() == batch.casefold()
                              for x in getattr(self, "lots", [])):
            problems.append("nomor batch duplikat")
        seen.add(key)
        if problems:
            errors.append({"baris": index, "kode": kode, "batch": batch, "masalah": problems})
        else:
            rows.append({"kode": kode, "batch": batch, "expired": exp.isoformat(), "qty": qty,
                         "hpp_satuan": max(0, parse_int(row.get("hpp_satuan", 0))),
                         "harga_satuan": max(0, parse_int(row.get("harga_satuan", 0)))})
    if errors:
        return {"ok": False, "errors": errors, "rows": len(raw), "valid": len(rows), "created": 0}
    if dry_run:
        return {"ok": True, "errors": [], "rows": len(raw), "valid": len(rows), "created": 0,
                "preview": rows}
    snapshot = copy.deepcopy(self.lots)
    try:
        for row in rows:
            lot = self.add_lot(row["kode"], row["batch"], row["expired"], row["qty"], user)
            lot["hpp_satuan"] = row["hpp_satuan"]
            lot["harga_satuan"] = row["harga_satuan"]
        self.log_event(user, "Impor batch CSV", f"{len(rows)} batch")
        self.save()
    except Exception:
        self.lots = snapshot
        self.save()
        raise
    return {"ok": True, "errors": [], "rows": len(raw), "valid": len(rows), "created": len(rows)}


def _batch_export_csv(self, path, kode=None):
    fields = ["id", "kode", "nama", "batch", "expired", "qty_awal", "qty_sisa",
              "status", "hpp_satuan", "harga_satuan", "dibuat", "user"]
    rows = _batch_report(self, kode)
    with open(path, "w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.DictWriter(fh, fieldnames=fields, extrasaction="ignore")
        writer.writeheader()
        for row in rows:
            writer.writerow(row)
    return len(rows)


def _batch_lot_edit(self, lot_id, *, expired=None, qty_sisa=None, hpp_satuan=None,
                    harga_satuan=None, reason="", user=""):
    lot = self.find_lot(lot_id)
    if not lot:
        raise BatchValidationError("Batch tidak ditemukan.")
    if lot.get("status", "Aktif") != BATCH_STATUS_ACTIVE:
        raise BatchValidationError("Hanya batch aktif yang bisa diubah.")
    reason = str(reason or "").strip()
    if not reason:
        raise BatchValidationError("Alasan perubahan wajib dicatat.")
    before = copy.deepcopy(lot)
    if expired is not None:
        d = parse_date(expired)
        if not d:
            raise BatchValidationError("Tanggal kedaluwarsa tidak valid.")
        lot["expired"] = d.isoformat()
    if qty_sisa is not None:
        qty_sisa = int(qty_sisa)
        qty_awal = int(lot.get("qty_awal", lot.get("qty", 0)))
        if qty_sisa < 0 or qty_sisa > qty_awal:
            raise BatchValidationError("Saldo sisa harus di antara 0 dan jumlah awal.")
        # Hindari merusak saldo yang sudah dialokasikan ke transaksi historis.
        allocated = sum(int(a.get("qty", 0)) for trx in self.transactions
                        if trx.get("status") == "Aktif"
                        for a in trx.get("batch_allocations", []) if a.get("lot_id") == lot_id)
        if qty_sisa < 0 or qty_sisa + allocated > qty_awal:
            raise BatchValidationError("Perubahan bertentangan dengan alokasi transaksi historis.")
        lot["qty_sisa"] = qty_sisa
    if hpp_satuan is not None:
        lot["hpp_satuan"] = max(0, int(hpp_satuan))
    if harga_satuan is not None:
        lot["harga_satuan"] = max(0, int(harga_satuan))
    lot.setdefault("riwayat_perubahan", []).append({"waktu": now_str(), "user": user,
        "alasan": reason, "sebelum": before, "sesudah": {k: v for k, v in lot.items() if k != "riwayat_perubahan"}})
    self.log_event(user, "Ubah data batch", f"{lot_id}: {reason}")
    self.save()
    return lot


def _batch_lot_create_receipt(self, kode, batch, expired, qty, *, tanggal=None, supplier="",
                              hpp_satuan=None, harga_satuan=None, user="", ref=""):
    """Penerimaan batch atomik: transaksi masuk dan pencatatan lot dibuat bersama."""
    if kode not in self.products:
        raise BatchValidationError("Barang tidak ditemukan.")
    exp = parse_date(expired)
    if not exp:
        raise BatchValidationError("Tanggal kedaluwarsa tidak valid.")
    qty = int(qty)
    if qty <= 0:
        raise BatchValidationError("Jumlah penerimaan harus lebih dari nol.")
    batch = str(batch or "").strip()
    if not batch:
        raise BatchValidationError("Nomor batch wajib diisi.")
    if any(x.get("kode") == kode and str(x.get("batch", "")).strip().casefold() == batch.casefold()
           for x in getattr(self, "lots", [])):
        raise BatchValidationError("Nomor batch sudah pernah digunakan untuk barang ini.")
    before_lots = copy.deepcopy(getattr(self, "lots", []))
    before_transactions = copy.deepcopy(self.transactions)
    before_counter = copy.deepcopy(self.counter)
    try:
        lot = self.add_lot(kode, batch, exp.isoformat(), qty, user)
        lot["qty_awal"] = qty
        lot["qty_sisa"] = qty
        p = self.products[kode]
        lot["hpp_satuan"] = int(p.get("hpp", 0) if hpp_satuan is None else hpp_satuan)
        lot["harga_satuan"] = int(p.get("harga", 0) if harga_satuan is None else harga_satuan)
        lot["supplier"] = str(supplier or "").strip()
        lot["tanggal_terima"] = (parse_date(tanggal) or dt.date.today()).isoformat()
        lot["ref_penerimaan"] = str(ref or "")
        self.add_transactions([{"kode": kode, "jumlah": qty, "harga": lot["harga_satuan"]}],
                              lot["tanggal_terima"], "Masuk", "Pembelian" if supplier else "Hasil produksi",
                              catatan=f"Penerimaan batch {batch}", supplier=supplier, user=user,
                              ref=ref or lot["id"], persist=False)
        self.log_event(user, "Penerimaan batch", f"{kode}/{batch}: {qty}")
        self.save()
        return lot
    except Exception:
        self.lots = before_lots
        self.transactions = before_transactions
        self.counter = before_counter
        self._dirty = True
        self.save()
        raise


def _batch_consumption_plan(self, kode, qty, strategy=None, *, allow_expired=False):
    qty = int(qty)
    if qty <= 0:
        raise BatchValidationError("Jumlah alokasi harus lebih dari nol.")
    rows = _batch_rows_for_strategy(self, kode, strategy, include_expired=allow_expired)
    available = sum(r["qty_sisa"] for r in rows)
    if available < qty:
        raise StockError(f"Batch layak tersedia {available}; kebutuhan {qty}.")
    remain, plan = qty, []
    for row in rows:
        take = min(remain, row["qty_sisa"])
        if take:
            plan.append({"lot_id": row["id"], "kode": kode, "batch": row.get("batch", ""),
                         "expired": row.get("expired", ""), "qty": take,
                         "strategy": str(strategy or _batch_strategy(self)).upper()})
            remain -= take
        if remain == 0:
            break
    return plan


def _batch_allocate_manual(self, trx_id, lot_id, qty, user="", reason=""):
    """Alokasi manual untuk transaksi lama; tidak mengubah total stok ledger."""
    trx = self.find_transaction(trx_id)
    lot = self.find_lot(lot_id)
    qty = int(qty)
    if not trx or trx.get("status") != "Aktif" or trx.get("jenis") != "Keluar":
        raise BatchValidationError("Pilih transaksi keluar aktif.")
    if not lot or lot.get("kode") != trx.get("kode") or lot.get("status", "Aktif") != "Aktif":
        raise BatchValidationError("Batch tidak cocok atau tidak aktif.")
    if qty <= 0:
        raise BatchValidationError("Jumlah alokasi harus lebih dari nol.")
    already = sum(int(x.get("qty", 0)) for x in trx.get("batch_allocations", []))
    if already + qty > int(trx.get("jumlah", 0)):
        raise BatchValidationError("Alokasi batch melebihi jumlah transaksi.")
    _batch_ensure_remaining(lot)
    if qty > int(lot["qty_sisa"]):
        raise StockError("Saldo batch tidak cukup.")
    exp = parse_date(lot.get("expired", ""))
    if exp and exp < dt.date.today():
        raise BatchValidationError("Batch kedaluwarsa tidak dapat dialokasikan.")
    lot["qty_sisa"] -= qty
    trx.setdefault("batch_allocations", []).append({"lot_id": lot_id, "batch": lot.get("batch", ""),
        "qty": qty, "expired": lot.get("expired", ""), "manual": True, "alasan": reason})
    trx["batch_unallocated"] = int(trx["jumlah"]) - already - qty
    self.log_event(user, "Alokasi batch manual", f"{trx_id}/{lot_id}: {qty} {reason}")
    self.save()
    return trx


def _batch_unallocate_manual(self, trx_id, lot_id, qty, user="", reason=""):
    trx = self.find_transaction(trx_id)
    if not trx or trx.get("status") != "Aktif":
        raise BatchValidationError("Transaksi aktif tidak ditemukan.")
    qty = int(qty)
    if qty <= 0:
        raise BatchValidationError("Jumlah harus lebih dari nol.")
    allocations = trx.get("batch_allocations", [])
    left, removed = qty, 0
    for item in list(reversed(allocations)):
        if item.get("lot_id") != lot_id or left <= 0:
            continue
        take = min(left, int(item.get("qty", 0)))
        item["qty"] = int(item.get("qty", 0)) - take
        left -= take
        removed += take
        lot = self.find_lot(lot_id)
        if lot:
            _batch_ensure_remaining(lot)
            lot["qty_sisa"] += take
        if item["qty"] == 0:
            allocations.remove(item)
    if left:
        raise BatchValidationError(f"Jumlah yang dialokasikan ke batch ini tidak cukup; kurang {left}.")
    trx["batch_unallocated"] = int(trx.get("jumlah", 0)) - sum(int(a.get("qty", 0)) for a in allocations)
    self.log_event(user, "Batalkan alokasi batch", f"{trx_id}/{lot_id}: {removed} {reason}")
    self.save()
    return removed


def _batch_allocation_audit(self):
    rows = []
    for trx in self.transactions:
        if trx.get("status") != "Aktif" or trx.get("jenis") != "Keluar":
            continue
        allocations = trx.get("batch_allocations", [])
        allocated = sum(int(a.get("qty", 0)) for a in allocations)
        if allocations or trx.get("alasan") in ("Penjualan", "Penjualan produk"):
            expected = int(trx.get("jumlah", 0))
            rows.append({"trx_id": trx.get("id"), "kode": trx.get("kode"), "tanggal": trx.get("tanggal"),
                         "jumlah": expected, "teralokasi": allocated, "belum_teralokasi": expected-allocated,
                         "status": "OK" if allocated == expected else "BELUM LENGKAP"})
    return rows


def _batch_overview(self):
    report = _batch_report(self)
    active = [x for x in report if x.get("status") == "Aktif" and int(x.get("qty_sisa", 0)) > 0]
    expired = [x for x in report if x.get("status_batch") == "Kedaluwarsa"]
    soon = [x for x in report if x.get("status_batch") == "Segera kedaluwarsa"]
    quarantined = [x for x in report if x.get("status") == BATCH_STATUS_QUARANTINE]
    recalled = [x for x in report if x.get("status") == BATCH_STATUS_RECALLED]
    total_qty = sum(int(x.get("qty_sisa", 0)) for x in active)
    total_value = sum(_batch_lot_value(self, x) for x in active)
    return {"active_lots": len(active), "active_qty": total_qty, "inventory_value_hpp": total_value,
            "expired_lots": len(expired), "expired_qty": sum(int(x.get("qty_sisa", 0)) for x in expired),
            "soon_lots": len(soon), "soon_qty": sum(int(x.get("qty_sisa", 0)) for x in soon),
            "quarantine_lots": len(quarantined), "recall_lots": len(recalled),
            "allocation_issues": sum(1 for x in _batch_allocation_audit(self) if x["status"] != "OK")}


def _batch_get_movements(self, lot_id):
    lot = self.find_lot(lot_id)
    if not lot:
        raise BatchValidationError("Batch tidak ditemukan.")
    events = []
    for trx in self.transactions:
        if trx.get("kode") != lot.get("kode"):
            continue
        if trx.get("status") != "Aktif":
            continue
        allocated = sum(int(a.get("qty", 0)) for a in trx.get("batch_allocations", [])
                        if a.get("lot_id") == lot_id)
        if allocated:
            events.append({"tanggal": trx.get("tanggal"), "waktu": trx.get("waktu", ""),
                           "trx_id": trx.get("id"), "jenis": "Keluar", "qty": allocated,
                           "alasan": trx.get("alasan", ""), "user": trx.get("user", "")})
        elif trx.get("jenis") == "Masuk" and (trx.get("ref") == lot_id or
                                               lot.get("ref_penerimaan") == trx.get("ref")):
            events.append({"tanggal": trx.get("tanggal"), "waktu": trx.get("waktu", ""),
                           "trx_id": trx.get("id"), "jenis": "Masuk", "qty": int(trx.get("jumlah", 0)),
                           "alasan": trx.get("alasan", ""), "user": trx.get("user", "")})
    return sorted(events, key=lambda x: (x.get("tanggal", ""), x.get("waktu", ""), x.get("trx_id", "")))


def _batch_lot_label(self, lot_id):
    lot = self.find_lot(lot_id)
    if not lot:
        return str(lot_id)
    product = self.products.get(lot.get("kode"), {})
    return f"{lot.get('kode')} · {product.get('nama', '')} · Batch {lot.get('batch', '')} · Exp {lot.get('expired', '-')}"


def _batch_validate_all(self):
    """Kumpulan pemeriksaan statis; tidak mengubah data."""
    _ensure_ext(self)
    issues = []
    seen = set()
    for lot in self.lots:
        lot_id = str(lot.get("id", ""))
        kode = lot.get("kode")
        key = (kode, str(lot.get("batch", "")).strip().casefold())
        if not lot_id:
            issues.append({"level": "Error", "code": "LOT_ID_EMPTY", "lot": lot_id, "detail": "ID batch kosong"})
        if key in seen:
            issues.append({"level": "Error", "code": "LOT_DUPLICATE", "lot": lot_id, "detail": "Nomor batch ganda"})
        seen.add(key)
        if kode not in self.products:
            issues.append({"level": "Error", "code": "PRODUCT_MISSING", "lot": lot_id, "detail": f"Produk {kode} tidak ditemukan"})
        if not parse_date(lot.get("expired", "")):
            issues.append({"level": "Error", "code": "EXPIRY_INVALID", "lot": lot_id, "detail": "Tanggal kedaluwarsa tidak valid"})
        try:
            initial = int(lot.get("qty_awal", lot.get("qty", 0)))
            remaining = _batch_remaining(lot)
            if initial < 0 or remaining < 0 or remaining > initial:
                raise ValueError
        except (TypeError, ValueError):
            issues.append({"level": "Error", "code": "QTY_INVALID", "lot": lot_id, "detail": "Kuantitas batch tidak valid"})
        if lot.get("status") not in BATCH_STATUSES and lot.get("status", "Aktif") != "Aktif":
            issues.append({"level": "Warning", "code": "STATUS_UNKNOWN", "lot": lot_id, "detail": f"Status tidak dikenal: {lot.get('status')}"})
    for row in _batch_allocation_audit(self):
        if row["belum_teralokasi"] < 0:
            issues.append({"level": "Error", "code": "ALLOCATION_OVER", "lot": row["trx_id"], "detail": "Alokasi melebihi jumlah transaksi"})
        elif row["belum_teralokasi"] > 0 and row["status"] != "OK":
            issues.append({"level": "Warning", "code": "ALLOCATION_PARTIAL", "lot": row["trx_id"], "detail": f"Belum teralokasi {row['belum_teralokasi']} unit"})
    return issues


def _batch_set_status(self, lot_id, status, reason, user=""):
    if status not in BATCH_STATUSES:
        raise BatchValidationError("Status batch tidak dikenal.")
    if status == BATCH_STATUS_ACTIVE:
        raise BatchValidationError("Untuk mengaktifkan kembali batch, gunakan pelepasan karantina.")
    lot = self.find_lot(lot_id)
    if not lot:
        raise BatchValidationError("Batch tidak ditemukan.")
    reason = str(reason or "").strip()
    if not reason:
        raise BatchValidationError("Alasan perubahan status wajib diisi.")
    old = lot.get("status", "Aktif")
    lot.setdefault("status_history", []).append({"waktu": now_str(), "user": user,
                                                 "status_lama": old, "status_baru": status,
                                                 "alasan": reason})
    lot["status"] = status
    self.log_event(user, "Ubah status batch", f"{lot_id}: {old} -> {status} ({reason})")
    self.save()
    return lot


# Daftarkan layanan sebagai metode Store agar semua modul lama tetap kompatibel.
Store.batch_strategy = _batch_strategy
Store.batch_set_strategy = _batch_set_strategy
Store.batch_rows_for_strategy = _batch_rows_for_strategy
Store.batch_lot_value = _batch_lot_value
Store.batch_expiry_dashboard = _batch_expiry_dashboard
Store.batch_quarantine = _batch_quarantine
Store.batch_release_quarantine = _batch_release_quarantine
Store.batch_recall = _batch_recall
Store.batch_recall_report = _batch_recall_report
Store.batch_expiry_value_report = _batch_expiry_value_report
Store.batch_traceability = _batch_traceability
Store.batch_reconcile = _batch_reconcile
Store.batch_import_csv = _batch_import_csv
Store.batch_export_csv = _batch_export_csv
Store.batch_lot_edit = _batch_lot_edit
Store.batch_create_receipt = _batch_lot_create_receipt
Store.batch_consumption_plan = _batch_consumption_plan
Store.batch_allocate_manual = _batch_allocate_manual
Store.batch_unallocate_manual = _batch_unallocate_manual
Store.batch_allocation_audit = _batch_allocation_audit
Store.batch_overview = _batch_overview
Store.batch_get_movements = _batch_get_movements
Store.batch_lot_label = _batch_lot_label
Store.batch_validate_all = _batch_validate_all
Store.batch_set_status = _batch_set_status


# ==============================================================================
# TAHAP 8 — UI DESKTOP: WORKSPACE BATCH TERPADU
# UI dibangun sebagai jendela mandiri agar aman diintegrasikan dari halaman Alat,
# Pengaturan, Dashboard, dan laporan tanpa mengubah navigasi yang sudah ada.
# ==============================================================================

class BatchWorkspace(tk.Toplevel):
    """Workspace batch premium: KPI, pencarian, filter, status, recall, dan ekspor."""

    def __init__(self, parent, store, user=""):
        super().__init__(parent)
        self.store = store
        self.user = user
        self.title("Sakinah Mart · Pusat Kendali Batch")
        self.geometry("1180x760")
        self.minsize(920, 600)
        self.configure(bg=T.BG)
        self.transient(parent)
        self.query_var = tk.StringVar()
        self.status_var = tk.StringVar(value="Semua status")
        self.strategy_var = tk.StringVar(value=self.store.batch_strategy())
        self._build()
        self.refresh()
        self.grab_set()

    def _build(self):
        header = tk.Frame(self, bg=T.SIDEBAR, padx=24, pady=18)
        header.pack(fill="x")
        tk.Label(header, text="PUSAT KENDALI BATCH", bg=T.SIDEBAR, fg="#D9F2DF",
                 font=F(9, "bold")).pack(anchor="w")
        tk.Label(header, text="Kedaluwarsa · Traceability · FEFO / FIFO", bg=T.SIDEBAR,
                 fg="#FFFFFF", font=F(20, "bold")).pack(anchor="w", pady=(4, 2))
        tk.Label(header, text="Kelola batch secara terukur, audit alokasi, dan lakukan recall dengan jejak aktivitas.",
                 bg=T.SIDEBAR, fg="#BFE0C8", font=F(10)).pack(anchor="w")
        kpi = tk.Frame(self, bg=T.BG, padx=18, pady=14)
        kpi.pack(fill="x")
        self.kpi_labels = {}
        for key, title in (("active_lots", "Batch aktif"), ("active_qty", "Unit aktif"),
                           ("expired_qty", "Unit kedaluwarsa"), ("soon_qty", "Segera kedaluwarsa"),
                           ("allocation_issues", "Alokasi bermasalah")):
            card = tk.Frame(kpi, bg=T.CARD, highlightbackground=T.BORDER, highlightthickness=1, padx=12, pady=10)
            card.pack(side="left", fill="x", expand=True, padx=(0, 8))
            tk.Label(card, text=title, bg=T.CARD, fg=T.MUTED, font=F(9)).pack(anchor="w")
            val = tk.Label(card, text="—", bg=T.CARD, fg=T.TEXT, font=F(18, "bold"))
            val.pack(anchor="w", pady=(4, 0))
            self.kpi_labels[key] = val
        toolbar = tk.Frame(self, bg=T.BG, padx=18)
        toolbar.pack(fill="x", pady=(0, 10))
        tk.Label(toolbar, text="Cari batch / kode / nama", bg=T.BG, fg=T.MUTED, font=F(9)).pack(side="left")
        entry = ttk.Entry(toolbar, textvariable=self.query_var, width=28)
        entry.pack(side="left", padx=(8, 14), ipady=4)
        entry.bind("<KeyRelease>", lambda _e: self.refresh_table())
        ttk.Label(toolbar, text="Status").pack(side="left")
        ttk.Combobox(toolbar, textvariable=self.status_var, state="readonly", width=19,
                     values=["Semua status", *BATCH_STATUSES]).pack(side="left", padx=8)
        ttk.Label(toolbar, text="Metode").pack(side="left")
        ttk.Combobox(toolbar, textvariable=self.strategy_var, state="readonly", width=8,
                     values=["FEFO", "FIFO"]).pack(side="left", padx=8)
        RoundButton(toolbar, "Terapkan metode", self.apply_strategy, bg=T.PRIMARY_SOFT,
                    fg=T.TEXT, padx=10, pady=6).pack(side="left", padx=4)
        RoundButton(toolbar, "Ekspor CSV", self.export_csv, bg=T.SUCCESS_SOFT,
                    fg=T.TEXT, padx=10, pady=6).pack(side="right", padx=4)
        RoundButton(toolbar, "Audit batch", self.audit, bg=T.INFO_SOFT,
                    fg=T.TEXT, padx=10, pady=6).pack(side="right", padx=4)
        body = tk.Frame(self, bg=T.CARD, highlightbackground=T.BORDER, highlightthickness=1)
        body.pack(fill="both", expand=True, padx=18, pady=(0, 10))
        columns = ("id", "kode", "nama", "batch", "expired", "qty_awal", "qty_sisa", "status", "sisa_hari")
        self.tree = ttk.Treeview(body, columns=columns, show="headings", selectmode="browse")
        titles = {"id": "ID", "kode": "Kode", "nama": "Nama barang", "batch": "Nomor batch",
                  "expired": "Kedaluwarsa", "qty_awal": "Qty awal", "qty_sisa": "Saldo",
                  "status": "Status", "sisa_hari": "Sisa hari"}
        widths = {"id": 82, "kode": 75, "nama": 230, "batch": 115, "expired": 100,
                  "qty_awal": 75, "qty_sisa": 70, "status": 135, "sisa_hari": 75}
        for col in columns:
            self.tree.heading(col, text=titles[col])
            self.tree.column(col, width=widths[col], anchor="w" if col in ("nama", "batch") else "center")
        self.tree.tag_configure("expired", background=T.DANGER_SOFT, foreground=T.DANGER)
        self.tree.tag_configure("soon", background=T.WARN_SOFT, foreground=T.TEXT)
        self.tree.tag_configure("quarantine", background=T.VIOLET_SOFT, foreground=T.TEXT)
        ybar = ttk.Scrollbar(body, orient="vertical", command=self.tree.yview)
        xbar = ttk.Scrollbar(body, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=ybar.set, xscrollcommand=xbar.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        # Scrollbar vertikal batch tidak ditampilkan.
        # ybar.grid(row=0, column=1, sticky="ns")
        # Scrollbar horizontal batch tidak ditampilkan.
        # xbar.grid(row=1, column=0, sticky="ew")
        # Tetap dapat menggeser kolom dengan Shift + roda mouse.
        self.tree.bind("<Shift-MouseWheel>",
                       lambda e: (self.tree.xview_scroll(-1 if e.delta > 0 else 1, "units"), "break")[1],
                       add="+")
        body.rowconfigure(0, weight=1)
        body.columnconfigure(0, weight=1)
        actions = tk.Frame(self, bg=T.BG, padx=18, pady=10)
        actions.pack(fill="x")
        for title, fn, bg, fg in (
            ("Detail / traceability", self.detail, T.INFO_SOFT, T.TEXT),
            ("Karantina", self.quarantine, T.VIOLET_SOFT, T.TEXT),
            ("Lepas karantina", self.release, T.SUCCESS_SOFT, T.TEXT),
            ("Recall batch", self.recall, T.DANGER_SOFT, T.DANGER),
            ("Buang sisa", self.discard, T.DANGER_SOFT, T.DANGER),
            ("Selesai", self.destroy, T.CARD, T.TEXT),
        ):
            RoundButton(actions, title, fn, bg=bg, fg=fg, padx=12, pady=8).pack(side="left", padx=(0, 7))
        self.status_label = tk.Label(self, text="Siap", bg=T.BG, fg=T.MUTED, anchor="w", padx=18, pady=6)
        self.status_label.pack(fill="x")

    def refresh(self):
        try:
            summary = self.store.batch_overview()
            for key, label in self.kpi_labels.items():
                label.configure(text=num(summary.get(key, 0)))
            self.refresh_table()
        except Exception as exc:
            messagebox.showerror("Batch", str(exc), parent=self)

    def refresh_table(self):
        for iid in self.tree.get_children():
            self.tree.delete(iid)
        query = self.query_var.get().strip().casefold()
        status = self.status_var.get()
        for row in self.store.batch_report():
            lot = row
            product = self.store.products.get(lot.get("kode"), {})
            hay = " ".join(str(x) for x in (lot.get("id"), lot.get("kode"), product.get("nama"),
                                             lot.get("batch"), lot.get("expired"))).casefold()
            if query and query not in hay:
                continue
            if status != "Semua status" and lot.get("status") != status:
                continue
            tag = ""
            if row.get("status_batch") == "Kedaluwarsa":
                tag = "expired"
            elif row.get("status_batch") == "Segera kedaluwarsa":
                tag = "soon"
            elif row.get("status") == BATCH_STATUS_QUARANTINE:
                tag = "quarantine"
            self.tree.insert("", "end", iid=str(row["id"]), values=(
                row.get("id"), row.get("kode"), row.get("nama"), row.get("batch"), row.get("expired"),
                num(row.get("qty_awal", row.get("qty", 0))), num(row.get("qty_sisa", 0)),
                row.get("status"), "-" if row.get("sisa_hari") is None else row.get("sisa_hari")),
                tags=(tag,) if tag else ())
        self.status_label.configure(text=f"{len(self.tree.get_children())} batch ditampilkan · Metode aktif {self.store.batch_strategy()}")

    def selected_lot(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Pilih batch", "Pilih satu batch terlebih dahulu.", parent=self)
            return None
        return selected[0]

    def ask_reason(self, title, prompt):
        from tkinter.simpledialog import askstring
        return askstring(title, prompt, parent=self)

    def apply_strategy(self):
        try:
            self.store.batch_set_strategy(self.strategy_var.get(), self.user)
            self.refresh()
        except Exception as exc:
            messagebox.showerror("Metode alokasi", str(exc), parent=self)

    def export_csv(self):
        path = filedialog.asksaveasfilename(parent=self, title="Ekspor batch",
            defaultextension=".csv", filetypes=[("CSV", "*.csv")], initialfile="sakinah_mart_batch.csv")
        if not path:
            return
        try:
            count = self.store.batch_export_csv(path)
            self.status_label.configure(text=f"Ekspor berhasil: {count} batch · {path}")
        except Exception as exc:
            messagebox.showerror("Ekspor gagal", str(exc), parent=self)

    def audit(self):
        issues = self.store.batch_validate_all()
        reconcile = [x for x in self.store.batch_reconcile() if x["status"] == "SELISIH"]
        allocation = [x for x in self.store.batch_allocation_audit() if x["status"] != "OK"]
        summary = (f"Temuan validasi: {len(issues)}\nSelisih stok vs batch: {len(reconcile)}\n"
                   f"Alokasi belum lengkap: {len(allocation)}")
        if issues:
            summary += "\n\n" + "\n".join(f"{x['level']}: {x['detail']}" for x in issues[:12])
        if reconcile:
            summary += "\n\n" + "\n".join(f"{x['kode']}: buku besar {x['ledger_qty']} / batch {x['active_lot_qty']}"
                                           for x in reconcile[:12])
        messagebox.showinfo("Audit batch", summary, parent=self)

    def detail(self):
        lot_id = self.selected_lot()
        if not lot_id:
            return
        try:
            report = self.store.batch_recall_report(lot_id)
            events = self.store.batch_get_movements(lot_id)
            lot = report["lot"]
            body = [self.store.batch_lot_label(lot_id), "",
                    f"Status: {lot.get('status')}",
                    f"Saldo tersisa: {_batch_remaining(lot)}",
                    f"Riwayat alokasi keluar: {len(events)}",
                    f"Total unit keluar: {sum(x['qty'] for x in events if x['jenis'] == 'Keluar')}",
                    f"Recall: {lot.get('recall', {}).get('alasan', '-')}", "",
                    "Peristiwa terakhir:"]
            body.extend(f"{e['tanggal']} {e['jenis']} {e['qty']} unit · {e.get('alasan', '')}" for e in events[-15:])
            messagebox.showinfo("Detail batch", "\n".join(body), parent=self)
        except Exception as exc:
            messagebox.showerror("Detail batch", str(exc), parent=self)

    def quarantine(self):
        lot_id = self.selected_lot()
        if not lot_id:
            return
        reason = self.ask_reason("Karantina batch", "Alasan karantina:")
        if not reason:
            return
        try:
            self.store.batch_quarantine(lot_id, reason, self.user)
            self.refresh()
        except Exception as exc:
            messagebox.showerror("Karantina gagal", str(exc), parent=self)

    def release(self):
        lot_id = self.selected_lot()
        if not lot_id:
            return
        reason = self.ask_reason("Lepas karantina", "Alasan pelepasan:")
        if not reason:
            return
        try:
            self.store.batch_release_quarantine(lot_id, reason, self.user)
            self.refresh()
        except Exception as exc:
            messagebox.showerror("Pelepasan gagal", str(exc), parent=self)

    def recall(self):
        lot_id = self.selected_lot()
        if not lot_id:
            return
        if not messagebox.askyesno("Konfirmasi recall", "Batch akan diblokir dari alokasi penjualan. Lanjutkan?", parent=self):
            return
        reason = self.ask_reason("Recall batch", "Alasan recall:")
        if not reason:
            return
        try:
            self.store.batch_recall(lot_id, reason, self.user)
            self.refresh()
        except Exception as exc:
            messagebox.showerror("Recall gagal", str(exc), parent=self)

    def discard(self):
        lot_id = self.selected_lot()
        if not lot_id:
            return
        if not messagebox.askyesno("Konfirmasi buang", "Sisa batch akan dicatat sebagai barang kedaluwarsa/rusak.", parent=self):
            return
        try:
            qty = self.store.discard_lot(lot_id, self.user)
            messagebox.showinfo("Batch dibuang", f"{qty} unit dicatat keluar.", parent=self)
            self.refresh()
        except Exception as exc:
            messagebox.showerror("Gagal membuang batch", str(exc), parent=self)


def open_batch_workspace(app):
    """Titik integrasi aman untuk tombol/halaman lama."""
    store = getattr(app, "store", None)
    if store is None:
        store = getattr(app, "db", None)
    if store is None:
        messagebox.showerror("Batch", "Objek penyimpanan tidak ditemukan.")
        return
    user = getattr(app, "current_user", "") or getattr(app, "user", "")
    try:
        BatchWorkspace(app.root if hasattr(app, "root") else app, store, str(user))
    except Exception as exc:
        messagebox.showerror("Batch", str(exc))


# ==============================================================================
# TAHAP 8 — TEST REGRESI TERARAH
# Jalankan: python Sakinah_Mart_Inventory.py --test-batch
# Pengujian memakai direktori sementara dan tidak menyentuh data pengguna.
# ==============================================================================

def run_batch_regression_tests():
    import unittest

    class BatchRegressionTests(unittest.TestCase):
        def setUp(self):
            self.tmp = tempfile.TemporaryDirectory()
            self.store = Store(os.path.join(self.tmp.name, "data.json"))
            # Reset ke dataset demo yang deterministik.
            self.store.factory_reset("kosong", "test")
            if not self.store.products:
                self.store.products = {}
            self.store.add_product({"kode": "TEST001", "nama": "Barang Uji 1", "kategori": "Food",
                "satuan": "pcs", "stok_awal": 0, "stok_min": 0, "harga": 10000, "hpp": 5000,
                "lokasi": "Uji"}, "test")
            self.kode = "TEST001"

        def tearDown(self):
            self.tmp.cleanup()

        def add(self, batch, exp, qty):
            return self.store.add_lot(self.kode, batch, exp, qty, "test")

        def test_fefo_order(self):
            a = self.add("B-APR", "2027-04-01", 3)
            b = self.add("B-JAN", "2027-01-01", 4)
            plan = self.store.batch_consumption_plan(self.kode, 5, "FEFO")
            self.assertEqual([x["lot_id"] for x in plan], [b["id"], a["id"]])
            self.assertEqual([x["qty"] for x in plan], [4, 1])

        def test_fifo_order_uses_creation_order(self):
            first = self.add("B-LAMA", "2027-12-01", 2)
            self.add("B-BARU", "2027-01-01", 2)
            plan = self.store.batch_consumption_plan(self.kode, 1, "FIFO")
            self.assertEqual(plan[0]["lot_id"], first["id"])

        def test_expired_excluded_from_plan(self):
            self.add("EXPIRED", "2020-01-01", 5)
            with self.assertRaises(StockError):
                self.store.batch_consumption_plan(self.kode, 1, "FEFO")

        def test_duplicate_batch_rejected_case_insensitive(self):
            self.add("Unique", "2027-01-01", 1)
            with self.assertRaises(ValueError):
                self.add("UNIQUE", "2027-02-01", 1)

        def test_quarantine_blocks_plan(self):
            lot = self.add("Q-1", "2027-01-01", 2)
            self.store.batch_quarantine(lot["id"], "cek kualitas", "test")
            with self.assertRaises(StockError):
                self.store.batch_consumption_plan(self.kode, 1, "FEFO")

        def test_recall_blocks_plan_and_tracks(self):
            lot = self.add("R-1", "2027-01-01", 2)
            self.store.batch_recall(lot["id"], "hasil uji tidak sesuai", "test")
            with self.assertRaises(StockError):
                self.store.batch_consumption_plan(self.kode, 1, "FEFO")
            self.assertEqual(self.store.batch_recall_report(lot["id"])["remaining"], 2)

        def test_expiry_dashboard(self):
            self.add("PAST", "2020-01-01", 2)
            report = self.store.batch_expiry_dashboard()
            self.assertEqual(sum(len(v) for v in report.values()), 1)
            self.assertEqual(len(report["expired"]), 1)

        def test_manual_allocation_and_unallocation(self):
            lot = self.add("M-1", "2027-01-01", 5)
            # Create a matching stock ledger for an existing outgoing transaction.
            self.store.update_product(self.kode, {"stok_awal": 5}, "test")
            trx = self.store.add_transactions([{"kode": self.kode, "jumlah": 2}], today_iso(),
                "Keluar", "Sampel/promosi", user="test")[0]
            self.store.batch_allocate_manual(trx["id"], lot["id"], 2, "test", "migrasi")
            self.assertEqual(self.store.find_lot(lot["id"])["qty_sisa"], 3)
            self.store.batch_unallocate_manual(trx["id"], lot["id"], 1, "test", "koreksi")
            self.assertEqual(self.store.find_lot(lot["id"])["qty_sisa"], 4)

        def test_reconcile_flags_unmapped_opening_stock(self):
            self.store.update_product(self.kode, {"stok_awal": 10}, "test")
            self.add("PARTIAL", "2027-01-01", 3)
            row = next(x for x in self.store.batch_reconcile() if x["kode"] == self.kode)
            self.assertEqual(row["status"], "SELISIH")
            self.assertEqual(row["difference"], 7)

        def test_lot_edit_requires_reason_and_preserves_history(self):
            lot = self.add("EDIT-1", "2027-01-01", 4)
            with self.assertRaises(BatchValidationError):
                self.store.batch_lot_edit(lot["id"], expired="2027-02-01")
            self.store.batch_lot_edit(lot["id"], expired="2027-02-01", reason="koreksi label", user="test")
            self.assertEqual(lot["expired"], "2027-02-01")
            self.assertEqual(len(lot["riwayat_perubahan"]), 1)

        def test_save_reload_keeps_batch_fields(self):
            lot = self.add("PERSIST", "2027-05-01", 7)
            self.store.save()
            loaded = Store(self.store.path)
            self.assertTrue(any(x.get("id") == lot["id"] for x in loaded.lots))
            self.assertEqual(loaded.batch_strategy(), "FEFO")

        def test_report_contains_value(self):
            lot = self.add("VAL-1", "2027-05-01", 4)
            lot["hpp_satuan"] = 5000
            summary = self.store.batch_overview()
            self.assertGreaterEqual(summary["inventory_value_hpp"], 20000)

    suite = unittest.defaultTestLoader.loadTestsFromTestCase(BatchRegressionTests)
    result = unittest.TextTestRunner(verbosity=2).run(suite)
    return result.wasSuccessful()


if __name__ == "__main__" and "--test-batch" in sys.argv:
    raise SystemExit(0 if run_batch_regression_tests() else 1)



# ==============================================================================
# TAHAP 8B — OPERASI LANJUTAN DAN PAKET LAPORAN
# ==============================================================================

def _batch_suggest_picklist(self, kode, qty, strategy=None):
    """Daftar picking untuk petugas gudang dengan informasi lokasi dan risiko expiry."""
    plan = self.batch_consumption_plan(kode, qty, strategy)
    today = dt.date.today()
    result = []
    for idx, item in enumerate(plan, 1):
        lot = self.find_lot(item["lot_id"])
        product = self.products.get(kode, {})
        exp = parse_date(lot.get("expired", "")) if lot else None
        days = (exp - today).days if exp else None
        result.append({"urutan": idx, "kode": kode, "nama": product.get("nama", kode),
            "lokasi": product.get("lokasi", "-"), "lot_id": item["lot_id"],
            "batch": item["batch"], "expired": item["expired"], "qty_ambil": item["qty"],
            "saldo_sebelum": _batch_remaining(lot), "sisa_hari": days,
            "strategi": item["strategy"], "instruksi": f"Ambil {item['qty']} unit dari batch {item['batch']}"})
    return result


def _batch_fefo_compliance(self, start=None, end=None):
    """Audit apakah transaksi penjualan mengikuti urutan FEFO yang berlaku pada saat ini."""
    start_iso = start.isoformat() if isinstance(start, dt.date) else str(start or "")
    end_iso = end.isoformat() if isinstance(end, dt.date) else str(end or "9999-12-31")
    issues = []
    for trx in self.transactions:
        date = str(trx.get("tanggal", ""))[:10]
        if trx.get("status") != "Aktif" or trx.get("jenis") != "Keluar":
            continue
        if trx.get("alasan") not in ("Penjualan", "Penjualan produk") or not (start_iso <= date <= end_iso):
            continue
        allocations = trx.get("batch_allocations", [])
        if not allocations:
            issues.append({"trx_id": trx.get("id"), "kode": trx.get("kode"), "tanggal": date,
                           "status": "TIDAK TERLACAK", "detail": "Penjualan tidak memiliki alokasi batch"})
            continue
        allocated_lots = [self.find_lot(a.get("lot_id")) for a in allocations]
        allocated_lots = [x for x in allocated_lots if x]
        if len(allocated_lots) != len(allocations):
            issues.append({"trx_id": trx.get("id"), "kode": trx.get("kode"), "tanggal": date,
                           "status": "LOT HILANG", "detail": "Ada referensi batch yang tidak ditemukan"})
            continue
        if any(parse_date(x.get("expired", "")) and parse_date(x["expired"]) < parse_date(date)
               for x in allocated_lots):
            issues.append({"trx_id": trx.get("id"), "kode": trx.get("kode"), "tanggal": date,
                           "status": "KEDALUWARSA", "detail": "Transaksi mengalokasikan batch kedaluwarsa"})
    return issues


def _batch_expiry_notification_text(self, as_of=None):
    buckets = self.batch_expiry_dashboard(as_of=as_of)
    messages = []
    if buckets["expired"]:
        qty = sum(x["qty_sisa"] for x in buckets["expired"])
        messages.append(f"{len(buckets['expired'])} batch kedaluwarsa ({qty} unit) perlu diblokir dan ditindaklanjuti.")
    if buckets["today"]:
        messages.append(f"{len(buckets['today'])} batch kedaluwarsa hari ini.")
    if buckets["7_days"]:
        messages.append(f"{len(buckets['7_days'])} batch akan kedaluwarsa dalam 7 hari.")
    if buckets["warning"]:
        messages.append(f"{len(buckets['warning'])} batch berada dalam ambang peringatan.")
    if not messages:
        messages.append("Tidak ada batch aktif yang masuk ambang peringatan kedaluwarsa.")
    return "\n".join(messages)


def _batch_recall_csv(self, lot_id, path):
    report = self.batch_recall_report(lot_id)
    fields = ["trx_id", "tanggal", "waktu", "kode", "nama", "qty", "user", "ref"]
    with open(path, "w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.DictWriter(fh, fieldnames=fields, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(report["sold_allocations"])
    return len(report["sold_allocations"])


def _batch_ageing_report(self, as_of=None):
    as_of = as_of or dt.date.today()
    rows = []
    for lot in self.batch_report():
        qty = int(lot.get("qty_sisa", 0))
        if qty <= 0:
            continue
        received = parse_date(lot.get("tanggal_terima") or lot.get("dibuat", "")[:10])
        age = (as_of - received).days if received else None
        product = self.products.get(lot.get("kode"), {})
        cost = int(lot.get("hpp_satuan", product.get("hpp", 0)) or 0)
        rows.append({"lot_id": lot.get("id"), "kode": lot.get("kode"), "nama": lot.get("nama"),
            "batch": lot.get("batch"), "received": received.isoformat() if received else "",
            "age_days": age, "qty_sisa": qty, "nilai_hpp": qty * cost,
            "expired": lot.get("expired"), "status": lot.get("status")})
    return sorted(rows, key=lambda r: (r["age_days"] is None, -(r["age_days"] or 0), r["kode"] or ""))


def _batch_ageing_summary(self, as_of=None):
    rows = self.batch_ageing_report(as_of)
    groups = [
        ("0-7 hari", lambda n: 0 <= n <= 7),
        ("8-30 hari", lambda n: 8 <= n <= 30),
        ("31-60 hari", lambda n: 31 <= n <= 60),
        ("61-90 hari", lambda n: 61 <= n <= 90),
        (">90 hari", lambda n: n > 90),
    ]
    result = []
    for label, predicate in groups:
        chosen = [r for r in rows if r["age_days"] is not None and predicate(r["age_days"])]
        result.append({"kelompok": label, "lot_count": len(chosen),
                       "qty": sum(r["qty_sisa"] for r in chosen),
                       "nilai_hpp": sum(r["nilai_hpp"] for r in chosen)})
    unknown = [r for r in rows if r["age_days"] is None]
    if unknown:
        result.append({"kelompok": "Tanggal terima tidak diketahui", "lot_count": len(unknown),
                       "qty": sum(r["qty_sisa"] for r in unknown),
                       "nilai_hpp": sum(r["nilai_hpp"] for r in unknown)})
    return result


def _batch_expiry_html(self, path, as_of=None):
    buckets = self.batch_expiry_dashboard(as_of)
    title = "Laporan Batch dan Kedaluwarsa"
    sections = []
    for key, label in (("expired", "Kedaluwarsa"), ("today", "Kedaluwarsa Hari Ini"),
                       ("7_days", "Kedaluwarsa ≤ 7 Hari"), ("warning", "Dalam Ambang Peringatan"),
                       ("safe", "Aman")):
        sections.append(f"<h2>{label}</h2>")
        sections.append("<table><thead><tr><th>Kode</th><th>Barang</th><th>Batch</th><th>Exp</th><th>Sisa</th></tr></thead><tbody>")
        for row in buckets[key]:
            cells = [row.get("kode", ""), row.get("nama", ""), row.get("batch", ""),
                     row.get("expired", ""), row.get("qty_sisa", 0)]
            sections.append("<tr>" + "".join("<td>" + html_escape(str(v)) + "</td>" for v in cells) + "</tr>")
        sections.append("</tbody></table>")
    document = ("<!doctype html><html lang='id'><meta charset='utf-8'><title>" + title +
        "</title><style>body{font:14px Segoe UI,Arial;margin:32px;color:#12301D}"
        "h1{color:#087A3A}table{border-collapse:collapse;width:100%;margin-bottom:24px}"
        "th,td{border:1px solid #DDEBE0;padding:8px;text-align:left}th{background:#E8F5EB}"
        "tr:nth-child(even){background:#F6FBF7}</style><h1>" + title + "</h1><p>Per tanggal " +
        (as_of or dt.date.today()).isoformat() + "</p>" + "".join(sections) + "</html>")
    with open(path, "w", encoding="utf-8") as fh:
        fh.write(document)
    return path


def _batch_summary_by_product(self):
    report = self.batch_report()
    grouped = defaultdict(lambda: {"kode": "", "nama": "", "lot_count": 0, "qty": 0,
                                   "expired_qty": 0, "soon_qty": 0, "value_hpp": 0})
    for row in report:
        kode = row.get("kode", "")
        entry = grouped[kode]
        entry["kode"], entry["nama"] = kode, row.get("nama", kode)
        entry["lot_count"] += 1
        qty = int(row.get("qty_sisa", 0))
        entry["qty"] += qty
        entry["value_hpp"] += _batch_lot_value(self, row)
        if row.get("status_batch") == "Kedaluwarsa":
            entry["expired_qty"] += qty
        elif row.get("status_batch") == "Segera kedaluwarsa":
            entry["soon_qty"] += qty
    return sorted(grouped.values(), key=lambda x: (x["expired_qty"] > 0, x["soon_qty"] > 0, x["kode"]), reverse=True)


def _batch_require_batch_for_sale(self, kode):
    """Kebijakan untuk produk: wajib alokasi batch atau tetap kompatibel dengan ledger lama."""
    return bool(self.products.get(kode, {}).get("batch_required", False))


def _batch_product_policy(self, kode, required=True, default_strategy=None, user=""):
    if kode not in self.products:
        raise BatchValidationError("Produk tidak ditemukan.")
    if default_strategy is not None and str(default_strategy).upper() not in ("FEFO", "FIFO"):
        raise BatchValidationError("Metode default harus FEFO atau FIFO.")
    product = self.products[kode]
    old = {"batch_required": bool(product.get("batch_required", False)),
           "batch_strategy": product.get("batch_strategy")}
    product["batch_required"] = bool(required)
    if default_strategy:
        product["batch_strategy"] = str(default_strategy).upper()
    product.setdefault("batch_policy_history", []).append({"waktu": now_str(), "user": user,
        "sebelum": old, "sesudah": {"batch_required": product["batch_required"],
        "batch_strategy": product.get("batch_strategy")}})
    self.log_event(user, "Ubah kebijakan batch", f"{kode}: wajib={required}, metode={default_strategy or 'global'}")
    self.save()
    return product


def _batch_validate_sale_policy(self, kode, qty, strategy=None):
    if not self.batch_require_batch_for_sale(kode):
        return {"required": False, "available": self.stock_of(kode), "plan": []}
    plan = self.batch_consumption_plan(kode, qty, strategy or self.products[kode].get("batch_strategy"))
    return {"required": True, "available": sum(x["qty_sisa"] for x in self.batch_rows_for_strategy(kode, strategy)),
            "plan": plan}


def _batch_dashboard_cards(self):
    overview = self.batch_overview()
    recon = self.batch_reconcile()
    overview["reconciliation_issues"] = sum(1 for x in recon if x["status"] == "SELISIH")
    overview["unallocated_sales"] = sum(x["belum_teralokasi"] for x in self.batch_allocation_audit()
                                         if x["belum_teralokasi"] > 0)
    overview["estimated_loss_expired"] = sum(_batch_lot_value(self, x)
        for x in self.batch_report() if x.get("status_batch") == "Kedaluwarsa")
    overview["expiry_message"] = self.batch_expiry_notification_text()
    return overview


def _batch_create_supplier_lot(self, kode, supplier, batch, expired, qty, *, received_date=None,
                               purchase_price=None, user="", reference=""):
    """Alias eksplisit untuk proses penerimaan pemasok."""
    supplier = str(supplier or "").strip()
    if not supplier:
        raise BatchValidationError("Pemasok wajib dipilih untuk penerimaan pembelian.")
    if not any(str(s.get("nama", "")).casefold() == supplier.casefold() and s.get("aktif", True)
               for s in self.suppliers):
        raise BatchValidationError("Pemasok tidak ditemukan atau tidak aktif.")
    return self.batch_create_receipt(kode, batch, expired, qty, tanggal=received_date,
        supplier=supplier, harga_satuan=purchase_price, user=user, ref=reference)


def _batch_close_expired(self, user="", *, dry_run=True):
    """Rencana penutupan batch kedaluwarsa; eksekusi nyata tetap meminta konfirmasi per lot."""
    today = dt.date.today()
    rows = []
    for lot in self.lot_rows(active_only=True):
        exp = parse_date(lot.get("expired", ""))
        qty = _batch_remaining(lot)
        if exp and exp < today and qty > 0:
            rows.append({"lot_id": lot["id"], "kode": lot["kode"], "batch": lot["batch"],
                         "expired": exp.isoformat(), "qty": qty, "nilai_hpp": _batch_lot_value(self, lot)})
    if dry_run:
        return {"dry_run": True, "count": len(rows), "qty": sum(x["qty"] for x in rows), "lots": rows}
    results = []
    for row in rows:
        lot = self.find_lot(row["lot_id"])
        if lot and lot.get("status") == "Aktif":
            results.append({"lot_id": row["lot_id"], "discarded": self.discard_lot(row["lot_id"], user)})
    return {"dry_run": False, "count": len(results), "lots": results}


def _batch_html_escape(text):
    import html
    return html.escape(str(text), quote=True)


# Inject helpers and operations to Store.
Store.batch_suggest_picklist = _batch_suggest_picklist
Store.batch_fefo_compliance = _batch_fefo_compliance
Store.batch_expiry_notification_text = _batch_expiry_notification_text
Store.batch_recall_csv = _batch_recall_csv
Store.batch_ageing_report = _batch_ageing_report
Store.batch_ageing_summary = _batch_ageing_summary
Store.batch_expiry_html = _batch_expiry_html
Store.batch_summary_by_product = _batch_summary_by_product
Store.batch_require_batch_for_sale = _batch_require_batch_for_sale
Store.batch_product_policy = _batch_product_policy
Store.batch_validate_sale_policy = _batch_validate_sale_policy
Store.batch_dashboard_cards = _batch_dashboard_cards
Store.batch_create_supplier_lot = _batch_create_supplier_lot
Store.batch_close_expired = _batch_close_expired

# html_escape is deliberately a small module-level wrapper used by the HTML report.
html_escape = _batch_html_escape


# ==============================================================================
# TAHAP 8B — REGRESI TAMBAHAN
# ==============================================================================

def run_batch_extended_tests():
    import unittest

    class BatchExtendedTests(unittest.TestCase):
        def setUp(self):
            self.tmp = tempfile.TemporaryDirectory()
            self.store = Store(os.path.join(self.tmp.name, "data.json"))
            self.store.factory_reset("kosong", "test")
            self.store.add_product({"kode": "EXT001", "nama": "Barang Uji 2", "kategori": "Food",
                "satuan": "pcs", "stok_awal": 0, "stok_min": 0, "harga": 12000, "hpp": 6000,
                "lokasi": "Rak X"}, "test")
            self.kode = "EXT001"

        def tearDown(self):
            self.tmp.cleanup()

        def lot(self, batch, expiry, qty):
            return self.store.add_lot(self.kode, batch, expiry, qty, "test")

        def test_picklist_contains_location_and_method(self):
            lot = self.lot("PICK-1", "2027-01-01", 4)
            rows = self.store.batch_suggest_picklist(self.kode, 2)
            self.assertEqual(rows[0]["lot_id"], lot["id"])
            self.assertEqual(rows[0]["qty_ambil"], 2)
            self.assertEqual(rows[0]["strategi"], "FEFO")

        def test_quarantine_release(self):
            lot = self.lot("Q-2", "2027-01-01", 3)
            self.store.batch_quarantine(lot["id"], "uji", "test")
            self.store.batch_release_quarantine(lot["id"], "hasil lolos", "test")
            self.assertEqual(lot["status"], "Aktif")

        def test_recall_export_and_report(self):
            lot = self.lot("R-2", "2027-01-01", 3)
            self.store.batch_recall(lot["id"], "uji", "test")
            report = self.store.batch_recall_report(lot["id"])
            self.assertEqual(report["lot"]["id"], lot["id"])
            self.assertEqual(self.store.batch_overview()["recall_lots"], 1)

        def test_product_batch_policy(self):
            product = self.store.batch_product_policy(self.kode, True, "FIFO", "test")
            self.assertTrue(product["batch_required"])
            self.assertEqual(product["batch_strategy"], "FIFO")
            self.lot("POLICY-1", "2027-05-01", 2)
            self.assertTrue(self.store.batch_validate_sale_policy(self.kode, 1)["required"])

        def test_batch_summary_groups_by_product(self):
            self.lot("S-1", "2027-01-01", 2)
            rows = self.store.batch_summary_by_product()
            self.assertEqual(len(rows), 1)
            self.assertEqual(rows[0]["qty"], 2)

        def test_ageing_report_handles_unknown_received_date(self):
            lot = self.lot("AGE-1", "2027-01-01", 3)
            lot.pop("dibuat", None)
            rows = self.store.batch_ageing_report()
            self.assertEqual(rows[0]["qty_sisa"], 3)

        def test_expired_close_dry_run_is_read_only(self):
            lot = self.lot("OLD-1", "2020-01-01", 3)
            before = len(self.store.transactions)
            plan = self.store.batch_close_expired(dry_run=True)
            self.assertEqual(plan["count"], 1)
            self.assertEqual(len(self.store.transactions), before)
            self.assertEqual(lot["status"], "Aktif")

        def test_compliance_reports_unallocated_sale(self):
            self.store.update_product(self.kode, {"stok_awal": 5}, "test")
            self.store.add_transactions([{"kode": self.kode, "jumlah": 1}], today_iso(),
                "Keluar", "Penjualan", user="test")
            self.assertEqual(len(self.store.batch_fefo_compliance()), 1)

    suite = unittest.defaultTestLoader.loadTestsFromTestCase(BatchExtendedTests)
    result = unittest.TextTestRunner(verbosity=2).run(suite)
    return result.wasSuccessful()


if __name__ == "__main__" and "--test-batch-extended" in sys.argv:
    raise SystemExit(0 if run_batch_extended_tests() else 1)



# ==============================================================================
# TAHAP 8C — VALIDASI PROSES, ANALITIK RISIKO, DAN OPERASIONAL HARIAN
# ==============================================================================

def _batch_product_risk(self, kode=None, as_of=None):
    as_of = as_of or dt.date.today()
    result = []
    for item in self.batch_report(kode):
        qty = int(item.get("qty_sisa", 0))
        if qty <= 0 or item.get("status") != "Aktif":
            continue
        exp = parse_date(item.get("expired", ""))
        product = self.products.get(item.get("kode"), {})
        days = (exp - as_of).days if exp else None
        reasons = []
        severity = 0
        if exp is None:
            reasons.append("Tanggal kedaluwarsa tidak valid")
            severity += 2
        elif days < 0:
            reasons.append("Sudah kedaluwarsa")
            severity += 5
        elif days == 0:
            reasons.append("Kedaluwarsa hari ini")
            severity += 5
        elif days <= 7:
            reasons.append("Kedaluwarsa dalam 7 hari")
            severity += 4
        elif days <= int(self.settings.get("expired_warn_days", 14)):
            reasons.append("Melewati ambang peringatan")
            severity += 2
        if qty >= max(1, int(product.get("stok_min", 0)) * 3):
            reasons.append("Kuantitas batch tinggi dibanding stok minimum")
            severity += 1
        value = _batch_lot_value(self, item)
        result.append({"lot_id": item.get("id"), "kode": item.get("kode"), "nama": item.get("nama"),
            "batch": item.get("batch"), "qty": qty, "nilai_hpp": value, "sisa_hari": days,
            "risk_score": severity, "reasons": reasons,
            "risk": "Kritis" if severity >= 5 else "Tinggi" if severity >= 4 else
                    "Sedang" if severity >= 2 else "Rendah"})
    return sorted(result, key=lambda r: (-r["risk_score"], r["sisa_hari"] if r["sisa_hari"] is not None else 99999))


def _batch_operational_checklist(self, as_of=None):
    as_of = as_of or dt.date.today()
    dashboard = self.batch_dashboard_cards()
    checklist = []
    if dashboard["expired_lots"]:
        checklist.append({"prioritas": "Kritis", "tugas": "Tinjau batch kedaluwarsa",
                          "jumlah": dashboard["expired_lots"], "halaman": "batch"})
    if dashboard["soon_lots"]:
        checklist.append({"prioritas": "Tinggi", "tugas": "Prioritaskan penjualan batch mendekati kedaluwarsa",
                          "jumlah": dashboard["soon_lots"], "halaman": "batch"})
    if dashboard["allocation_issues"]:
        checklist.append({"prioritas": "Tinggi", "tugas": "Lengkapi alokasi batch penjualan",
                          "jumlah": dashboard["allocation_issues"], "halaman": "riwayat"})
    if dashboard["reconciliation_issues"]:
        checklist.append({"prioritas": "Tinggi", "tugas": "Rekonsiliasi saldo buku besar dan batch",
                          "jumlah": dashboard["reconciliation_issues"], "halaman": "alat"})
    if not checklist:
        checklist.append({"prioritas": "Normal", "tugas": "Tidak ada tindakan batch mendesak",
                          "jumlah": 0, "halaman": "batch"})
    return {"tanggal": as_of.isoformat(), "ringkasan": dashboard, "tasks": checklist}


def _batch_expiry_by_supplier(self):
    grouped = defaultdict(lambda: {"supplier": "", "lot_count": 0, "qty": 0, "expired_qty": 0,
                                   "soon_qty": 0, "value_hpp": 0})
    for row in self.batch_report():
        supplier = str(row.get("supplier") or "(tanpa pemasok)")
        entry = grouped[supplier]
        entry["supplier"] = supplier
        entry["lot_count"] += 1
        qty = int(row.get("qty_sisa", 0))
        entry["qty"] += qty
        entry["value_hpp"] += _batch_lot_value(self, row)
        if row.get("status_batch") == "Kedaluwarsa":
            entry["expired_qty"] += qty
        if row.get("status_batch") == "Segera kedaluwarsa":
            entry["soon_qty"] += qty
    return sorted(grouped.values(), key=lambda x: (-x["expired_qty"], -x["soon_qty"], x["supplier"]))


def _batch_lot_search(self, query="", status=None, kode=None, exp_from=None, exp_to=None):
    query = str(query or "").casefold().strip()
    d1, d2 = parse_date(exp_from) if exp_from else None, parse_date(exp_to) if exp_to else None
    rows = []
    for row in self.batch_report():
        if kode and row.get("kode") != kode:
            continue
        if status and row.get("status") != status:
            continue
        exp = parse_date(row.get("expired", ""))
        if d1 and (not exp or exp < d1):
            continue
        if d2 and (not exp or exp > d2):
            continue
        haystack = " ".join(str(row.get(k, "")) for k in ("id", "kode", "nama", "batch", "expired")).casefold()
        if query and query not in haystack:
            continue
        rows.append(row)
    return sorted(rows, key=lambda r: (parse_date(r.get("expired", "")) or dt.date.max,
                                       r.get("kode", ""), r.get("batch", "")))


def _batch_snapshot(self):
    """Snapshot ringkas untuk laporan tutup shift dan backup terverifikasi."""
    return {"generated_at": now_str(), "strategy": self.batch_strategy(),
        "overview": self.batch_dashboard_cards(),
        "reconciliation": self.batch_reconcile(),
        "allocation_audit": self.batch_allocation_audit(),
        "expiry_value": self.batch_expiry_value_report(),
        "ageing": self.batch_ageing_summary(),
        "risk": self.batch_product_risk(),
        "checklist": self.batch_operational_checklist()}


def _batch_snapshot_json(self, path):
    payload = self.batch_snapshot()
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(payload, fh, ensure_ascii=False, indent=2, default=str)
    return payload


Store.batch_product_risk = _batch_product_risk
Store.batch_operational_checklist = _batch_operational_checklist
Store.batch_expiry_by_supplier = _batch_expiry_by_supplier
Store.batch_lot_search = _batch_lot_search
Store.batch_snapshot = _batch_snapshot
Store.batch_snapshot_json = _batch_snapshot_json


def run_batch_operational_tests():
    import unittest

    class BatchOperationalTests(unittest.TestCase):
        def setUp(self):
            self.tmp = tempfile.TemporaryDirectory()
            self.store = Store(os.path.join(self.tmp.name, "data.json"))
            self.store.factory_reset("kosong", "test")
            self.store.add_product({"kode": "OPS001", "nama": "Barang Uji 3", "kategori": "Food",
                "satuan": "pcs", "stok_awal": 0, "stok_min": 2, "harga": 8000, "hpp": 4000,
                "lokasi": "Rak OPS"}, "test")

        def tearDown(self):
            self.tmp.cleanup()

        def test_search_by_query(self):
            lot = self.store.add_lot("OPS001", "SEARCH-1", "2027-05-01", 5, "test")
            self.assertEqual(len(self.store.batch_lot_search("SEARCH-1")), 1)
            self.assertEqual(self.store.batch_lot_search("missing"), [])

        def test_snapshot_has_audit_sections(self):
            self.store.add_lot("OPS001", "SNAP-1", "2027-05-01", 5, "test")
            snap = self.store.batch_snapshot()
            self.assertIn("overview", snap)
            self.assertIn("reconciliation", snap)
            self.assertIn("risk", snap)

        def test_supplier_summary(self):
            lot = self.store.add_lot("OPS001", "SUP-1", "2027-05-01", 5, "test")
            lot["supplier"] = "Supplier A"
            rows = self.store.batch_expiry_by_supplier()
            self.assertEqual(rows[0]["supplier"], "Supplier A")
            self.assertEqual(rows[0]["qty"], 5)

        def test_risk_detects_expired_lot(self):
            self.store.add_lot("OPS001", "RISK-1", "2020-01-01", 5, "test")
            risks = self.store.batch_product_risk()
            self.assertEqual(risks[0]["risk"], "Kritis")

    suite = unittest.defaultTestLoader.loadTestsFromTestCase(BatchOperationalTests)
    result = unittest.TextTestRunner(verbosity=2).run(suite)
    return result.wasSuccessful()


if __name__ == "__main__" and "--test-batch-operational" in sys.argv:
    raise SystemExit(0 if run_batch_operational_tests() else 1)



def run_batch_export_tests():
    import unittest

    class BatchExportTests(unittest.TestCase):
        def setUp(self):
            self.tmp = tempfile.TemporaryDirectory()
            self.store = Store(os.path.join(self.tmp.name, "data.json"))
            self.store.factory_reset("kosong", "test")
            self.store.add_product({"kode": "EXP001", "nama": "Barang Uji 4", "kategori": "Food",
                "satuan": "pcs", "stok_awal": 0, "stok_min": 0, "harga": 5000, "hpp": 2500,
                "lokasi": "Rak E"}, "test")
            self.store.add_lot("EXP001", "HTML-1", "2027-06-01", 6, "test")

        def tearDown(self):
            self.tmp.cleanup()

        def test_json_snapshot_is_valid_json(self):
            path = os.path.join(self.tmp.name, "snapshot.json")
            self.store.batch_snapshot_json(path)
            with open(path, encoding="utf-8") as fh:
                data = json.load(fh)
            self.assertIn("overview", data)

        def test_html_expiry_report_is_written(self):
            path = os.path.join(self.tmp.name, "expiry.html")
            self.store.batch_expiry_html(path)
            with open(path, encoding="utf-8") as fh:
                content = fh.read()
            self.assertIn("Laporan Batch dan Kedaluwarsa", content)
            self.assertIn("HTML-1", content)

    suite = unittest.defaultTestLoader.loadTestsFromTestCase(BatchExportTests)
    result = unittest.TextTestRunner(verbosity=2).run(suite)
    return result.wasSuccessful()


if __name__ == "__main__" and "--test-batch-export" in sys.argv:
    raise SystemExit(0 if run_batch_export_tests() else 1)


# ==============================================================================
# PERBAIKAN NAVIGASI SIDEBAR + MATRIKS REGRESI OPERASIONAL V3
# ==============================================================================
# Sidebar dibangun ulang dengan geometri yang eksplisit. Implementasi ini
# mempertahankan kontrak lama: setiap NavItem tetap menjadi anak langsung dari
# frame navigasi, sehingga fungsi go(), status aktif, dan shortcut tetap bekerja.
def _sakinah_build_sidebar_v3(self):
    side = tk.Frame(self.shell, bg=T.SIDEBAR, width=px(250))
    side.grid(row=0, column=0, sticky="ns")
    side.grid_propagate(False)
    # Tidak menonaktifkan pack propagation: menu harus memperoleh tinggi nyata.
    banner = GradientCanvas(side, BRAND_GRADIENT, height=px(104))
    banner.pack(side="top", fill="x")
    banner.set_logo(sakinah_logo("plate", px(200)))
    self.brand_sub = tk.Label(side, text="", font=F(9, "bold"), fg=T.PRIMARY, bg=T.SIDEBAR, anchor="center")
    self.brand_sub.pack(side="top", fill="x", pady=(px(8), px(6)))
    self.update_branding()

    bottom = tk.Frame(side, bg=T.SIDEBAR)
    bottom.pack(side="bottom", fill="x", padx=px(14), pady=(px(8), px(10)))
    user_card = tk.Frame(bottom, bg=T.SIDEBAR_HOVER)
    user_card.pack(fill="x")
    tk.Label(user_card, text="👤", font=FE(13), bg=T.SIDEBAR_HOVER,
             fg=T.TEXT).pack(side="left", padx=px(9), pady=px(8))
    info = tk.Frame(user_card, bg=T.SIDEBAR_HOVER)
    info.pack(side="left", fill="x", expand=True, padx=(0, px(4)))
    tk.Label(info, text=trunc(self.user_name, 20), font=F(10, "bold"), fg=T.TEXT,
             bg=T.SIDEBAR_HOVER, anchor="w").pack(fill="x")
    tk.Label(info, text=f"{self.role}  •  {self.user}", font=F(8), fg=T.MUTED,
             bg=T.SIDEBAR_HOVER, anchor="w").pack(fill="x")
    RoundButton(bottom, "Keluar", self.logout, bg=T.CHIP, fg=T.TEXT,
                padx=14, pady=6, parent_bg=T.SIDEBAR).pack(fill="x", pady=(px(8), 0))

    # Frame menu dipasang di antara identitas dan profil. Setiap item memiliki
    # tinggi minimum agar tidak terlipat ketika DPI Windows diperbesar.
    nav = tk.Frame(side, bg=T.SIDEBAR, height=px(420))
    nav.pack(side="top", fill="both", expand=True, padx=0, pady=(px(2), px(4)))
    nav.pack_propagate(True)
    self.nav_items = {}
    for key, icon, label, hint in self.NAV:
        item = NavItem(nav, icon, label, hint, lambda k=key: self.go(k))
        item.configure(height=px(34))
        item.pack(side="top", fill="x", expand=False, pady=0)
        item.pack_propagate(False)
        self.nav_items[key] = item
    # Refresh paint after all widgets exist; prevents stale foreground colors
    # after switching between the light and dark palettes.
    for item in self.nav_items.values():
        item._paint(False)

App.build_sidebar = _sakinah_build_sidebar_v3

# A small, explicit diagnostic helps distinguish a rendering regression from a
# navigation-data regression without touching the user's persistent data.
def sidebar_diagnostic(app):
    report = {"nav_count_expected": len(app.NAV),
              "nav_count_built": len(app.nav_items),
              "missing_keys": sorted(set(k for k, *_ in app.NAV) - set(app.nav_items)),
              "items": []}
    for key, item in app.nav_items.items():
        try:
            report["items"].append({"key": key, "mapped": bool(item.winfo_ismapped()),
                                    "height": int(item.winfo_height()),
                                    "text": str(item.text.cget("text"))})
        except (tk.TclError, AttributeError):
            report["items"].append({"key": key, "mapped": False, "height": 0,
                                    "text": "<widget error>"})
    return report


# Matriks QA V3: kasus batas yang bermakna untuk status stok.
# Data ini adalah test case representatif, bukan data inventori atau baris pengisi.
SAKINAH_QA_MATRIX = [
    (-1, 0, "Habis"),
    (0, 0, "Habis"),
    (1, 0, "Aman"),
    (1, 1, "Menipis"),
    (10, 10, "Menipis"),
    (11, 10, "Waspada"),
    (15, 10, "Waspada"),
    (16, 10, "Aman"),
    (100, 10, "Aman"),
    (5, 10, "Menipis"),
]

def run_v3_matrix_tests():
    import unittest

    class UtilityMatrixTests(unittest.TestCase):
        def test_stock_status_boundary_cases(self):
            for stock, minimum, expected in SAKINAH_QA_MATRIX:
                with self.subTest(stock=stock, minimum=minimum):
                    self.assertEqual(stock_status(stock, minimum), expected)

        def test_sidebar_definition_is_complete(self):
            keys = [entry[0] for entry in App.NAV]
            self.assertEqual(len(keys), len(set(keys)))
            self.assertTrue(all(key in App.PAGE_CLASSES for key in keys))

    suite = unittest.defaultTestLoader.loadTestsFromTestCase(UtilityMatrixTests)
    result = unittest.TextTestRunner(verbosity=2).run(suite)
    return result.wasSuccessful()

if __name__ == "__main__" and "--test-v3-matrix" in sys.argv:
    raise SystemExit(0 if run_v3_matrix_tests() else 1)


# ==============================================================================
# TAHAP 9 — BERANDA PELANGGAN, AKSES ADMIN/STAFF, DAN ETALASE PEMESANAN
# Lapisan UI tambahan: mempertahankan modul inventori yang sudah ada.
# ==============================================================================

class CustomerStorefront(tk.Frame):
    """Beranda dan katalog pelanggan tanpa akun/login."""
    def __init__(self, master, app):
        super().__init__(master, bg=T.BG)
        self.app = app
        self.store = app.store
        self.cart = {}
        self.favorites = set()
        self.query = tk.StringVar()
        self.category = tk.StringVar(value="Semua kategori")
        self.sort_mode = tk.StringVar(value="Rekomendasi")
        self.only_favorites = tk.BooleanVar(value=False)
        self._build()

    def _build(self):
        # Etalase pelanggan memakai palet putih-hijau tersendiri agar dashboard inventori
        # internal tetap menggunakan tema yang telah dipilih pengelola.
        C = {
            "bg": SK["bg"], "panel": SK["white"], "panel2": SK["soft"],
            "line": SK["line"], "text": SK["text"], "muted": SK["muted"],
            "gold": SK["green"], "gold2": SK["deep"], "green": SK["green"],
            "blue": SK["deep"], "chip": SK["soft"]
        }
        self._storefront_colors = C
        self.configure(bg=C["bg"])

        # Layout customer: menu samping tetap di kiri, konten dinamis di kanan.
        shell = tk.Frame(self, bg=C["bg"])
        shell.pack(fill="both", expand=True)
        # Sidebar botanical sage: khusus navigasi pelanggan, tanpa mengubah panel admin.
        sidebar_tint = "#F8FCF9"
        self.customer_sidebar = tk.Frame(shell, bg=sidebar_tint, width=px(262),
                                         highlightthickness=1, highlightbackground="#DDECE1")
        self.customer_sidebar.pack(side="left", fill="y")
        self.customer_sidebar.pack_propagate(False)

        brand = tk.Frame(self.customer_sidebar, bg=sidebar_tint, padx=px(20), pady=px(20))
        brand.pack(fill="x")
        self._store_logo = sakinah_logo("clean", px(170))
        if self._store_logo:
            logo_label = tk.Label(brand, image=self._store_logo, bg=sidebar_tint)
            logo_label.image = self._store_logo
            logo_label.pack()
        tk.Label(brand, text="Sakinah Mart", font=F(14, "bold"), fg=SK["text"], bg=sidebar_tint).pack(
            pady=(px(10), 0))
        tk.Label(brand, text="Lengkap, Murah dan Bersahabat", font=F(8), fg=SK["muted"],
                 bg=sidebar_tint).pack(pady=(px(2), 0))
        tk.Frame(self.customer_sidebar, bg=SK["line"], height=1).pack(fill="x", padx=px(18), pady=(0, px(14)))

        tk.Label(self.customer_sidebar, text="MENU PELANGGAN", font=F(8, "bold"), fg=SK["muted"],
                 bg=sidebar_tint).pack(anchor="w", padx=px(26), pady=(0, px(8)))
        nav_host = tk.Frame(self.customer_sidebar, bg=sidebar_tint)
        nav_host.pack(fill="x", padx=px(12))
        self.customer_nav_items = {}
        nav_items = [
            ("home", "home", "Beranda", self.show_landing),
            ("catalog", "grid", "Katalog Produk", self.show_catalog),
            ("cart", "cart", "Keranjang", self.show_cart),
            ("track", "receipt", "Pesanan Saya", self.track_order),
            ("favorites", "heart", "Favorit Saya", self.show_favorites),
            ("points", "gift", "Poin & Voucher", lambda: self.show_placeholder("points")),
            ("settings", "gear", "Pengaturan", lambda: self.show_placeholder("settings")),
        ]
        for key, icon, label, command in nav_items:
            nav_type = CatalogNavButton if key == "catalog" else NavButton
            button = nav_type(nav_host, icon, label, lambda k=key: self._navigate_customer(k))
            button.pack(fill="x", pady=px(2))
            # Bentuk tuple lama dipertahankan: (item, bar, glyph, title, command)
            self.customer_nav_items[key] = (button, None, None, button, command)

        # Dasar menu samping: kartu akun dan tombol keluar.
        # Kanvas ombak hijau, tampil nyata pada dasar sidebar. Elemen akun tetap interaktif.
        sidebar_bottom_canvas = tk.Canvas(self.customer_sidebar, bg=sidebar_tint,
                                          bd=0, highlightthickness=0, height=px(192))
        sidebar_bottom_canvas.pack(side="bottom", fill="x")
        def paint_sidebar_waves(_event=None):
            c = sidebar_bottom_canvas
            c.delete("wave")
            w, h = max(c.winfo_width(), px(262)), max(c.winfo_height(), px(192))
            # Ombak berlapis: latar sage, mint, lalu aksen hijau pada tepian bawah.
            c.create_polygon(0, h-px(43), w*.17, h-px(65), w*.38, h-px(58),
                             w*.61, h-px(39), w, h-px(77), w, h, 0, h,
                             smooth=True, splinesteps=36, fill="#E0F3DE", outline="", tags="wave")
            c.create_polygon(0, h-px(26), w*.17, h-px(46), w*.43, h-px(26),
                             w*.70, h-px(49), w, h-px(26), w, h, 0, h,
                             smooth=True, splinesteps=36, fill="#B9E4A8", outline="", tags="wave")
            c.create_polygon(0, h-px(11), w*.24, h-px(24), w*.49, h-px(12),
                             w*.77, h-px(30), w, h-px(10), w, h, 0, h,
                             smooth=True, splinesteps=36, fill="#0B8847", outline="", tags="wave")
            c.tag_lower("wave")
        sidebar_bottom_canvas.bind("<Configure>", paint_sidebar_waves)
        sidebar_bottom = tk.Frame(sidebar_bottom_canvas, bg=sidebar_tint, padx=px(14))
        sidebar_bottom_canvas.create_window(0, px(4), window=sidebar_bottom,
                                            anchor="nw", tags="actions")
        sidebar_bottom_canvas.bind("<Configure>",
              lambda e: (paint_sidebar_waves(), sidebar_bottom_canvas.itemconfigure("actions", width=e.width)))

        def exit_customer_area():
            # Akhiri sesi pelanggan lalu kembali ke beranda awal. Data akun, pesanan, poin,
            # dan inventori tetap tersimpan.
            self.store.customer_session_username = ""
            self.store.save()
            self.app.show_login()

        self.account_card = AccountCard(sidebar_bottom, command=self._open_customer_header_menu)
        self.account_card.pack(fill="x")
        self.header_account = self.account_card
        PillButton(sidebar_bottom, "Keluar", exit_customer_area, kind="danger", icon="power",
                   height=44).pack(fill="x", pady=(px(10), 0))

        self.customer_main = tk.Frame(shell, bg=C["bg"])
        self.customer_main.pack(side="left", fill="both", expand=True)
        self.content_header = tk.Frame(self.customer_main, bg=C["bg"], padx=px(26), pady=px(16))
        self.content_header.pack(fill="x")
        tk.Frame(self.customer_main, bg=SK["line"], height=1).pack(fill="x")

        title_box = tk.Frame(self.content_header, bg=C["bg"])
        title_box.pack(side="left")
        self.page_icon_label = tk.Label(title_box, bg=C["bg"])
        self.page_icon_label.pack(side="left", padx=(0, px(14)))
        text_box = tk.Frame(title_box, bg=C["bg"])
        text_box.pack(side="left")
        self.page_title_label = tk.Label(text_box, text="Beranda", font=F(20, "bold"), fg=SK["deep"],
                                         bg=C["bg"], anchor="w")
        self.page_title_label.pack(anchor="w")
        self.page_subtitle_label = tk.Label(text_box, text="", font=F(9), fg=SK["body"], bg=C["bg"], anchor="w")
        self.page_subtitle_label.pack(anchor="w", pady=(px(2), 0))

        # Kontrol di kanan: kategori, urutan, pencarian, keranjang (dibuat membulat, bukan Combobox bawaan).
        self.header_controls = tk.Frame(self.content_header, bg=C["bg"])
        self.header_controls.pack(side="right")
        self.category_select = CatalogPremiumSelect(self.header_controls, self.category,
                                           ["Semua kategori"] + list(self.store.categories()), width=176)
        self.sort_select = CatalogPremiumSelect(self.header_controls, self.sort_mode,
                                       ["Rekomendasi", "Nama A–Z", "Harga terendah", "Harga tertinggi",
                                        "Stok terbanyak"], width=158)
        self.search_box = CatalogPremiumSearch(self.header_controls, self.query, "Cari produk...", width=240)
        self.header_cart_button = PillButton(self.header_controls, "0", self.show_cart, kind="primary",
                                             icon="cart", height=44, min_width=86, font=F(11, "bold"))
        # Nama atribut lama tetap tersedia untuk kode lain.
        self.search_entry = self.search_box.entry
        self.category_box, self.sort_box = self.category_select, self.sort_select
        self._header_state = None
        self.content_header.bind("<Configure>", self._layout_header)
        self._layout_header()
        self._refresh_profile_button()

        body = ScrollFrame(self.customer_main, bg=C["bg"])
        body.pack(fill="both", expand=True, padx=px(18), pady=(px(12), px(4)))
        body.vsb.pack_forget()
        self.body_scroll = body
        inner = body.inner
        inner.configure(bg=C["bg"])

        self.landing_frame = tk.Frame(inner, bg=C["bg"])
        self.landing_frame.pack(fill="both", expand=True, pady=(px(4), px(8)))

        # Bar sosial yang tenang dan tidak mendominasi hero.
        social = tk.Frame(self.landing_frame, bg=C["bg"])
        social.pack(fill="x", padx=px(18), pady=(px(5), px(18)))
        tk.Label(social, text="Ikuti kami", font=F(9, "bold"), fg=C["text"],
                 bg=C["bg"]).pack(side="left", padx=(0, px(14)))
        def open_instagram(handle):
            import webbrowser
            webbrowser.open("https://www.instagram.com/" + handle.strip("@") + "/")
        for handle in ("@alifathonii", "@auliaadyllc"):
            link = tk.Label(social, text="◎  " + handle, font=F(9, "bold"),
                            fg=C["muted"], bg=C["bg"], cursor="hand2")
            link.pack(side="left", padx=(0, px(14)))
            link.bind("<Button-1>", lambda _e, h=handle: open_instagram(h))
            link.bind("<Enter>", lambda _e, w=link: w.configure(fg=C["gold"]))
            link.bind("<Leave>", lambda _e, w=link: w.configure(fg=C["muted"]))
        tk.Label(social, text="© Sakinah Mart", font=F(8), fg=C["muted"],
                 bg=C["bg"]).pack(side="right")

        pro_storefront_home(self, self.landing_frame, C)

        self.catalog_frame = tk.Frame(inner, bg=C["bg"])
        self.page_index = 0
        self._cols, self._resize_job = None, None
        self.page_size_var = tk.StringVar(value="12 / halaman")
        for var in (self.query, self.category, self.sort_mode, self.page_size_var):
            var.trace_add("write", lambda *_: self._on_catalog_filter())

        strip = tk.Frame(self.catalog_frame, bg=C["bg"])
        strip.pack(fill="x", pady=(px(4), px(14)))
        self.chip_row = tk.Frame(strip, bg=C["bg"])
        self.chip_row.pack(side="left")
        self.catalog_summary = tk.Label(strip, text="", font=F(9, "bold"), fg="#075B31", bg=C["bg"])
        self.catalog_summary.pack(side="right", padx=(px(12), px(4)))
        self._build_category_chips()

        self.grid = tk.Frame(self.catalog_frame, bg=C["bg"])
        self.grid.pack(fill="both", expand=True)
        self.grid.bind("<Configure>", self._on_grid_resize)

        self.pager = tk.Frame(self.catalog_frame, bg=C["bg"])
        self.pager.pack(fill="x", pady=(px(14), px(12)))
        self.pager.grid_columnconfigure(0, weight=1, uniform="pager")
        self.pager.grid_columnconfigure(2, weight=1, uniform="pager")
        self.pager_pages = tk.Frame(self.pager, bg=C["bg"])
        self.pager_pages.grid(row=0, column=1)
        size_box = tk.Frame(self.pager, bg=C["bg"])
        size_box.grid(row=0, column=2, sticky="e", padx=(0, px(4)))
        tk.Label(size_box, text="Tampilkan:", font=F(9), fg=SK["muted"], bg=C["bg"]).pack(
            side="left", padx=(0, px(10)))
        RoundSelect(size_box, self.page_size_var, ["12 / halaman", "24 / halaman", "48 / halaman"],
                    width=150, height=40).pack(side="left")
        self.placeholder_frame = tk.Frame(inner, bg=C["bg"])
        self.placeholder_title = tk.Label(self.placeholder_frame, text="", font=F(20, "bold"), fg=C["text"], bg=C["bg"])
        self.placeholder_title.pack(anchor="w", padx=px(8), pady=(px(12), px(6)))
        self.placeholder_text = tk.Label(self.placeholder_frame, text="", font=F(10), fg=C["muted"], bg=C["bg"],
                                         justify="left", wraplength=px(680))
        self.placeholder_text.pack(anchor="w", padx=px(8), pady=(0, px(18)))
        self.render_products()
        self._refresh_customer_account_card()
        self.show_landing()

    # ---------- header, filter, dan paginasi katalog ----------
    PAGE_META = {
        "home": ("home", "Selamat datang di Sakinah Mart"),
        "catalog": ("bag", "Temukan kebutuhan favoritmu dengan harga terbaik"),
        "favorites": ("heart", "Produk yang kamu simpan untuk dibeli nanti"),
        "points": ("gift", "Kumpulkan poin dan tukarkan dengan voucher"),
        "help": ("help", "Kami siap membantu kebutuhan belanjamu"),
        "settings": ("gear", "Atur profil dan preferensi akunmu"),
    }

    def _layout_header(self, event=None):
        """Sesuaikan kontrol header dengan lebar jendela agar tidak saling menimpa."""
        width = self.content_header.winfo_width()
        if width < 50:
            width = px(1400)
        state = (width >= px(1160), width >= px(980), width >= px(700))
        if state == getattr(self, "_header_state", None):
            return
        self._header_state = state
        show_category, show_sort, show_subtitle = state
        for widget in (self.header_cart_button, self.search_box, self.sort_select, self.category_select):
            widget.pack_forget()
        self.header_cart_button.pack(side="right")
        self.search_box.pack(side="right", padx=(px(10), 0))
        if show_sort:
            self.sort_select.pack(side="right", padx=(px(10), 0))
        if show_category:
            self.category_select.pack(side="right", padx=(px(10), 0))
        self.page_subtitle_label.pack_forget()
        if show_subtitle:
            self.page_subtitle_label.pack(anchor="w", pady=(px(2), 0))

    def _page_size(self):
        try:
            return max(1, int(str(self.page_size_var.get()).split()[0]))
        except (ValueError, IndexError):
            return 12

    @staticmethod
    def _calc_cols(width):
        return 3 if width >= px(1000) else (2 if width >= px(640) else 1)

    def _on_catalog_filter(self):
        """Setiap perubahan pencarian/kategori/urutan kembali ke halaman 1 dan membuka katalog."""
        self.page_index = 0
        self._sync_chips()
        if getattr(self, "customer_active_page", "home") not in ("catalog", "favorites"):
            self.show_catalog()
            return
        self.render_products()

    def _on_grid_resize(self, event):
        """Susun ulang jumlah kolom bila lebar area produk berubah."""
        if self._calc_cols(event.width) == self._cols or not self.catalog_frame.winfo_manager():
            return
        try:
            if self._resize_job:
                self.after_cancel(self._resize_job)
            self._resize_job = self.after(150, self.render_products)
        except tk.TclError:
            pass

    def _build_category_chips(self):
        for widget in self.chip_row.winfo_children():
            widget.destroy()
        self._chip_names = ["Semua kategori"] + list(self.store.categories())
        self._chips = {}
        current = self.category.get()
        for name in self._chip_names:
            all_items = name == "Semua kategori"
            chip = CatalogPremiumChip(self.chip_row, "Semua Produk" if all_items else name,
                        command=lambda n=name: self.category.set(n),
                        icon="grid" if all_items else sk_category_icon(name), selected=(name == current))
            chip.pack(side="left", padx=(0, px(8)))
            self._chips[name] = chip
        if hasattr(self, "category_select"):
            self.category_select.set_values(self._chip_names)

    def _sync_chips(self):
        if not hasattr(self, "chip_row"):
            return
        if ["Semua kategori"] + list(self.store.categories()) != getattr(self, "_chip_names", None):
            self._build_category_chips()
        current = self.category.get()
        for name, chip in self._chips.items():
            chip.set_selected(name == current)

    @staticmethod
    def _page_numbers(current, pages):
        """Nomor halaman yang ditampilkan; None = elipsis."""
        if pages <= 7:
            return list(range(pages))
        keep = sorted({0, pages - 1, current - 1, current, current + 1} & set(range(pages)))
        out, last = [], None
        for number in keep:
            if last is not None and number - last > 1:
                out.append(None)
            out.append(number)
            last = number
        return out

    def _render_pager(self, total, pages):
        if not hasattr(self, "pager_pages"):
            return
        for widget in self.pager_pages.winfo_children():
            widget.destroy()
        if total <= 0:
            self.pager.pack_forget()
            return
        if not self.pager.winfo_manager():
            self.pager.pack(fill="x", pady=(px(14), px(12)))
        current = self.page_index
        bg = self._storefront_colors["bg"]

        def add(text, target, icon=None, selected=False, enabled=True):
            chip = Chip(self.pager_pages, text, command=lambda t=target: self._goto_page(t), icon=icon,
                        selected=selected, width=42, height=40, radius=12)
            chip.set_enabled(enabled)
            chip.pack(side="left", padx=px(3))

        add("", 0, "chevrons_left", enabled=current > 0)
        add("", current - 1, "chevron_left", enabled=current > 0)
        for number in self._page_numbers(current, pages):
            if number is None:
                tk.Label(self.pager_pages, text="…", font=F(10, "bold"), fg=SK["muted"], bg=bg).pack(
                    side="left", padx=px(4))
            else:
                add(str(number + 1), number, selected=(number == current))
        add("", current + 1, "chevron_right", enabled=current < pages - 1)
        add("", pages - 1, "chevrons_right", enabled=current < pages - 1)

    def _goto_page(self, index):
        self.page_index = max(0, int(index))
        self.render_products()
        scroller = getattr(self, "body_scroll", None)
        if scroller is not None:
            try:
                scroller.scroll_top()
            except tk.TclError:
                pass

    # ---------- akun & menu ----------
    def _refresh_profile_button(self):
        """Segarkan kartu akun di dasar menu samping (nama, keterangan, dan avatar)."""
        card = getattr(self, "account_card", None)
        if card is None:
            return
        try:
            if not card.winfo_exists():
                return
        except tk.TclError:
            return
        account = self._current_customer()
        if account:
            name = account.get("nama") or account.get("username") or "Pelanggan"
            sub = f"Pelanggan  •  {account.get('points', 100)} poin"
        else:
            name, sub = "Masuk / Daftar", "Simpan akun dan poin"
        self._profile_photo_image = sk_avatar_image(account, px(40))
        card.set_account(name, sub, self._profile_photo_image)

    def _paint_customer_nav(self, key, hover=False):
        item = getattr(self, "customer_nav_items", {}).get(key)
        if item is None:
            return
        item[0].set_state(getattr(self, "customer_active_page", "home") == key)

    def _set_customer_active(self, key, title):
        self.customer_active_page = key
        self.page_title_label.configure(text=title)
        icon, subtitle = self.PAGE_META.get(key, ("bag", ""))
        self.page_subtitle_label.configure(text=subtitle)
        badge = sk_icon(icon, px(46), SK["green"], circle=SK["soft"])
        self.page_icon_label.configure(image=badge if badge is not None else "")
        self.page_icon_label.image = badge
        for nav_key in self.customer_nav_items:
            self._paint_customer_nav(nav_key)
        self._sync_chips()
        self._refresh_customer_account_card()

    def _refresh_favorites_nav_label(self):
        item = self.customer_nav_items.get("favorites")
        if item:
            item[0].set_text(f"Favorit Saya ({len(self.favorites)})" if self.favorites else "Favorit Saya")

    def _customer_accounts(self):
        if not hasattr(self.store, "customer_accounts"):
            self.store.customer_accounts = []
        return self.store.customer_accounts

    def _current_customer(self):
        username = getattr(self.store, "customer_session_username", "")
        if not username:
            return None
        return next((a for a in self._customer_accounts()
                     if a.get("username", "").casefold() == username.casefold()), None)

    def _open_customer_header_menu(self, event=None):
        """Menu akun native: ditutup otomatis ketika klik di luar atau menekan Esc."""
        account = self._current_customer()
        if not account:
            self.open_customer_account()
            return "break"
        menu = tk.Menu(self, tearoff=0, bg=self._storefront_colors["panel"],
                       fg=self._storefront_colors["text"], activebackground=self._storefront_colors["chip"],
                       activeforeground=self._storefront_colors["gold"], font=F(9))
        menu.add_command(label="Profil Saya", command=self.open_customer_account)
        menu.add_command(label="Poin & Voucher", command=lambda: self.show_placeholder("points"))
        menu.add_command(label="Pesanan Saya", command=self.track_order)
        menu.add_command(label="Pengaturan", command=lambda: self.show_placeholder("settings"))
        menu.add_separator()
        menu.add_command(label="Keluar", foreground="#C62828", command=lambda: self._logout_customer())
        try:
            card = self.header_account
            menu_h = max(menu.winfo_reqheight(), px(220))
            menu.tk_popup(card.winfo_rootx(), max(0, card.winfo_rooty() - menu_h - px(6)))
        finally:
            menu.grab_release()
        return "break"

    def _navigate_customer(self, key):
        item = self.customer_nav_items.get(key)
        if item:
            item[4]()

    def _refresh_customer_account_card(self):
        # Kompatibilitas dengan pemanggilan lama; kartu akun tidak lagi berada di sidebar.
        self._refresh_profile_button()

    def _customer_account_action(self):
        if self._current_customer():
            self._open_customer_header_menu()
        else:
            self.open_customer_account()

    def show_favorites(self):
        self.show_catalog()
        self.only_favorites.set(True)
        self._set_customer_active("favorites", "Favorit Saya")
        self.render_products()
        self._refresh_favorites_nav_label()

    def show_placeholder(self, kind):
        if self.landing_frame.winfo_manager(): self.landing_frame.pack_forget()
        if self.catalog_frame.winfo_manager(): self.catalog_frame.pack_forget()
        if self.placeholder_frame.winfo_manager(): self.placeholder_frame.pack_forget()
        for child in self.placeholder_frame.winfo_children():
            child.destroy()
        self.placeholder_frame.pack(fill="both", expand=True, padx=px(14), pady=px(18))
        C = self._storefront_colors
        if kind == "settings":
            self._set_customer_active("settings", "Pengaturan")
            self._build_customer_settings()
            return
        self.placeholder_title = tk.Label(self.placeholder_frame, text="", font=F(20, "bold"), fg=C["text"], bg=C["bg"])
        self.placeholder_title.pack(anchor="w", padx=px(8), pady=(px(12), px(6)))
        self.placeholder_text = tk.Label(self.placeholder_frame, text="", font=F(10), fg=C["muted"], bg=C["bg"],
                                         justify="left", wraplength=px(680))
        self.placeholder_text.pack(anchor="w", padx=px(8), pady=(0, px(18)))
        if kind == "points":
            account = self._current_customer()
            points = account.get("points", 100) if account else 0
            self.placeholder_title.configure(text="Poin & Voucher")
            self.placeholder_text.configure(text=(f"Saldo poin kamu saat ini: {points} poin.\n\n" if account else "Masuk atau daftar untuk mulai mengumpulkan poin.\n\n") + "Halaman voucher sedang disiapkan. Informasi poin ditampilkan dari akun yang tersedia; fitur penukaran belum aktif.")
            self._set_customer_active("points", "Poin & Voucher")
        else:
            self.placeholder_title.configure(text="Bantuan")
            self.placeholder_text.configure(text="Butuh bantuan? Kamu dapat menggunakan Lacak Pesanan untuk memeriksa status pesanan.\n\nUntuk pertanyaan lebih lanjut, hubungi pengelola Sakinah Mart. Pusat bantuan lengkap akan tersedia pada pembaruan berikutnya.")
            self._set_customer_active("help", "Bantuan")

    def _settings_section(self, parent, title, subtitle=None):
        C = self._storefront_colors
        frame = tk.Frame(parent, bg=C["panel"], padx=px(16), pady=px(14),
                         highlightthickness=1, highlightbackground=C["line"])
        frame.pack(fill="x", pady=(0, px(12)))
        tk.Label(frame, text=title, font=F(12, "bold"), fg=C["text"], bg=C["panel"]).pack(anchor="w")
        if subtitle:
            tk.Label(frame, text=subtitle, font=F(8), fg=C["muted"], bg=C["panel"],
                     wraplength=px(760), justify="left").pack(anchor="w", pady=(px(3), px(9)))
        return frame

    def _settings_field(self, parent, label, variable, show=None):
        C = self._storefront_colors
        tk.Label(parent, text=label, font=F(8, "bold"), fg=C["muted"], bg=C["panel"]).pack(anchor="w", pady=(px(6), px(2)))
        entry = styled_entry(parent, variable, width=48, font=F(9))
        if show: entry.configure(show=show)
        entry.pack(fill="x", ipady=px(3))
        return entry

    def _build_customer_settings(self):
        C = self._storefront_colors
        for child in self.placeholder_frame.winfo_children(): child.destroy()
        account = self._current_customer()
        if not account:
            panel = self._settings_section(self.placeholder_frame, "Pengaturan akun", "Masuk atau daftar terlebih dahulu untuk mengelola profil, alamat, keamanan, dan preferensi.")
            flat_button(panel, "Masuk / Daftar", self.open_customer_account, bg=C["gold"], fg="#FFFFFF",
                        font=F(9, "bold"), padx=px(12), pady=px(8)).pack(anchor="w", pady=(px(10), 0))
            return

        # Profil: setiap perubahan disimpan pada record akun pelanggan di Store.
        panel = self._settings_section(self.placeholder_frame, "Profil", "Perubahan tersimpan ke data akun dan tampil pada header setelah disimpan.")
        profile_vars = {k: tk.StringVar(value=account.get(k, "")) for k in ("nama", "telepon", "email")}
        self._settings_field(panel, "Nama lengkap", profile_vars["nama"])
        self._settings_field(panel, "Nomor HP / WhatsApp", profile_vars["telepon"])
        self._settings_field(panel, "Email", profile_vars["email"])
        photo_row = tk.Frame(panel, bg=C["panel"]); photo_row.pack(fill="x", pady=(px(10), 0))
        photo_text = tk.Label(photo_row, text=(os.path.basename(account.get("photo", "")) if account.get("photo") else "Belum ada foto profil"),
                              font=F(8), fg=C["muted"], bg=C["panel"])
        photo_text.pack(side="left", padx=(0, px(8)))
        def choose_photo():
            path = filedialog.askopenfilename(parent=self, title="Pilih foto profil", filetypes=[("Gambar", "*.png *.jpg *.jpeg *.bmp *.gif *.webp")])
            if not path: return
            try:
                profile_dir = os.path.join(BASE_DIR, "customer_profiles"); os.makedirs(profile_dir, exist_ok=True)
                ext = os.path.splitext(path)[1].lower()
                if ext not in (".png", ".jpg", ".jpeg", ".bmp", ".gif", ".webp"): ext = ".png"
                dest = os.path.join(profile_dir, re.sub(r"[^a-zA-Z0-9_.-]", "_", account["username"]) + ext)
                shutil.copyfile(path, dest); account["photo"] = os.path.relpath(dest, BASE_DIR)
                if self.store.save():
                    photo_text.configure(text=os.path.basename(dest)); self._refresh_profile_button()
                else: messagebox.showerror("Gagal menyimpan", "Data foto gagal disimpan.", parent=self)
            except OSError as exc: messagebox.showerror("Foto gagal disimpan", str(exc), parent=self)
        def remove_photo():
            account["photo"] = ""
            if self.store.save(): photo_text.configure(text="Belum ada foto profil"); self._refresh_profile_button()
            else: messagebox.showerror("Gagal menyimpan", "Perubahan foto gagal disimpan.", parent=self)
        flat_button(photo_row, "Unggah / Ganti foto", choose_photo, bg=C["chip"], fg=C["text"], font=F(8, "bold"), padx=px(9), pady=px(5)).pack(side="right")
        flat_button(photo_row, "Hapus foto", remove_photo, bg=C["chip"], fg=C["gold2"], font=F(8, "bold"), padx=px(9), pady=px(5)).pack(side="right", padx=(0, px(6)))
        def save_profile():
            name = profile_vars["nama"].get().strip()
            if not name:
                messagebox.showwarning("Profil", "Nama lengkap tidak boleh kosong.", parent=self); return
            account.update({k: profile_vars[k].get().strip() for k in profile_vars})
            if self.store.save(): self._refresh_profile_button(); messagebox.showinfo("Profil", "Profil berhasil disimpan.", parent=self)
            else: messagebox.showerror("Profil", "Profil gagal disimpan.", parent=self)
        flat_button(panel, "Simpan profil", save_profile, bg=C["gold"], fg="#FFFFFF", font=F(9, "bold"), padx=px(12), pady=px(7)).pack(anchor="e", pady=(px(10), 0))

        # Alamat tersimpan
        addresses = account.setdefault("addresses", [])
        address_panel = self._settings_section(self.placeholder_frame, "Alamat", "Simpan alamat pengiriman/pengambilan dan tandai satu alamat utama.")
        address_list = tk.Frame(address_panel, bg=C["panel"]); address_list.pack(fill="x")
        def render_addresses():
            for w in address_list.winfo_children(): w.destroy()
            for idx, item in enumerate(list(account.get("addresses", []))):
                row = tk.Frame(address_list, bg=C["panel2"], padx=px(9), pady=px(8)); row.pack(fill="x", pady=px(3))
                mark = "★ Utama · " if item.get("utama") else ""
                tk.Label(row, text=mark + item.get("label", "Alamat") + " — " + item.get("alamat", ""),
                         font=F(8), fg=C["text"], bg=C["panel2"], wraplength=px(500), justify="left").pack(side="left", fill="x", expand=True)
                flat_button(row, "Ubah", lambda i=idx: edit_address(i), bg=C["chip"], fg=C["text"], font=F(8), padx=px(6), pady=px(4)).pack(side="right", padx=(px(4), 0))
                flat_button(row, "Hapus", lambda i=idx: delete_address(i), bg=C["chip"], fg=C["gold2"], font=F(8), padx=px(6), pady=px(4)).pack(side="right")
                if not item.get("utama"):
                    flat_button(row, "Jadikan utama", lambda i=idx: set_default_address(i), bg=C["chip"], fg=C["green"], font=F(8), padx=px(6), pady=px(4)).pack(side="right", padx=(0, px(4)))
        def address_dialog(existing=None):
            label = simpledialog.askstring("Label alamat", "Nama alamat (mis. Rumah / Kos):", initialvalue=(existing or {}).get("label", ""), parent=self)
            if label is None: return
            address = simpledialog.askstring("Alamat", "Masukkan alamat lengkap:", initialvalue=(existing or {}).get("alamat", ""), parent=self)
            if address is None: return
            if not address.strip(): messagebox.showwarning("Alamat", "Alamat tidak boleh kosong.", parent=self); return
            if existing is None:
                account.setdefault("addresses", []).append({"label":label.strip() or "Alamat", "alamat":address.strip(), "utama":not account.get("addresses")})
            else:
                existing["label"] = label.strip() or "Alamat"; existing["alamat"] = address.strip()
            if self.store.save(): render_addresses()
            else: messagebox.showerror("Alamat", "Alamat gagal disimpan.", parent=self)
        def edit_address(i): address_dialog(account["addresses"][i])
        def delete_address(i):
            if not messagebox.askyesno("Hapus alamat", "Hapus alamat ini?", parent=self): return
            items = account.get("addresses", []); was_default = items[i].get("utama", False); items.pop(i)
            if was_default and items: items[0]["utama"] = True
            if self.store.save(): render_addresses()
            else: messagebox.showerror("Alamat", "Alamat gagal dihapus.", parent=self)
        def set_default_address(i):
            for j, item in enumerate(account.get("addresses", [])): item["utama"] = (i == j)
            if self.store.save(): render_addresses()
            else: messagebox.showerror("Alamat", "Alamat utama gagal disimpan.", parent=self)
        flat_button(address_panel, "+ Tambah alamat", lambda: address_dialog(), bg=C["chip"], fg=C["text"], font=F(8, "bold"), padx=px(10), pady=px(6)).pack(anchor="w", pady=(px(8), 0))
        render_addresses()

        # Keamanan
        security = self._settings_section(self.placeholder_frame, "Keamanan", "Kata sandi baru minimal 6 karakter.")
        old_pw, new_pw, confirm_pw = tk.StringVar(), tk.StringVar(), tk.StringVar()
        self._settings_field(security, "Kata sandi lama", old_pw, show="•")
        self._settings_field(security, "Kata sandi baru", new_pw, show="•")
        self._settings_field(security, "Konfirmasi kata sandi baru", confirm_pw, show="•")
        def change_password():
            if hash_pw(old_pw.get()) != account.get("password_hash"):
                messagebox.showwarning("Keamanan", "Kata sandi lama tidak sesuai.", parent=self); return
            if len(new_pw.get()) < 6:
                messagebox.showwarning("Keamanan", "Kata sandi baru minimal 6 karakter.", parent=self); return
            if new_pw.get() != confirm_pw.get():
                messagebox.showwarning("Keamanan", "Konfirmasi kata sandi baru tidak cocok.", parent=self); return
            account["password_hash"] = hash_pw(new_pw.get())
            if self.store.save():
                old_pw.set(""); new_pw.set(""); confirm_pw.set(""); messagebox.showinfo("Keamanan", "Kata sandi berhasil diganti.", parent=self)
            else: messagebox.showerror("Keamanan", "Kata sandi gagal disimpan.", parent=self)
        flat_button(security, "Ganti kata sandi", change_password, bg=C["gold"], fg="#FFFFFF", font=F(9, "bold"), padx=px(12), pady=px(7)).pack(anchor="e", pady=(px(10), 0))

        # Preferensi
        prefs = self._settings_section(self.placeholder_frame, "Preferensi", "Preferensi disimpan per akun.")
        prefs_data = account.setdefault("preferences", {})
        order_notify = tk.BooleanVar(value=prefs_data.get("notifikasi_pesanan", True))
        promo_notify = tk.BooleanVar(value=prefs_data.get("notifikasi_promo", False))
        tk.Checkbutton(prefs, text="Notifikasi status pesanan", variable=order_notify, bg=C["panel"], fg=C["text"],
                       selectcolor=C["panel2"], activebackground=C["panel"], activeforeground=C["text"]).pack(anchor="w", pady=px(3))
        tk.Checkbutton(prefs, text="Informasi promo dan penawaran", variable=promo_notify, bg=C["panel"], fg=C["text"],
                       selectcolor=C["panel2"], activebackground=C["panel"], activeforeground=C["text"]).pack(anchor="w", pady=px(3))
        def save_prefs():
            account["preferences"] = {"notifikasi_pesanan": order_notify.get(), "notifikasi_promo": promo_notify.get()}
            if self.store.save(): messagebox.showinfo("Preferensi", "Preferensi berhasil disimpan.", parent=self)
            else: messagebox.showerror("Preferensi", "Preferensi gagal disimpan.", parent=self)
        flat_button(prefs, "Simpan preferensi", save_prefs, bg=C["chip"], fg=C["text"], font=F(8, "bold"), padx=px(10), pady=px(6)).pack(anchor="e", pady=(px(8), 0))

        # Akun
        account_panel = self._settings_section(self.placeholder_frame, "Akun", "Keluar akan mengakhiri sesi pelanggan dan kembali ke beranda customer.")
        flat_button(account_panel, "Keluar dari akun", self._logout_customer, bg="#FDECEC", fg="#B3261E", font=F(9, "bold"), padx=px(12), pady=px(8)).pack(anchor="w", pady=(px(8), 0))

    def open_customer_account(self):
        """Buka profil pelanggan atau formulir pendaftaran untuk bonus anggota baru."""
        account = self._current_customer()
        win = tk.Toplevel(self.app.root)
        win.title("Akun Pelanggan — Sakinah Mart")
        win.configure(bg="#F5FAF1")
        win.geometry(f"{px(560)}x{px(760)}")
        win.minsize(px(500), px(640))
        win.transient(self.app.root)
        C = self._storefront_colors
        box = tk.Frame(win, bg=C["panel"], padx=px(24), pady=px(20))
        box.pack(fill="both", expand=True, padx=px(14), pady=px(14))
        if account:
            tk.Label(box, text="Akun Pelanggan", font=F(19, "bold"), fg=C["text"], bg=C["panel"]).pack(anchor="w")
            tk.Label(box, text=f"Halo, {account.get('nama', account.get('username', 'Pelanggan'))}!",
                     font=F(12, "bold"), fg=C["green"], bg=C["panel"]).pack(anchor="w", pady=(px(8), px(4)))
            tk.Label(box, text=f"Username: {account.get('username', '-')}", font=F(10), fg=C["muted"], bg=C["panel"]).pack(anchor="w")
            tk.Label(box, text=f"Bonus anggota: {account.get('points', 100)} poin", font=F(10, "bold"), fg=C["gold"], bg=C["panel"]).pack(anchor="w", pady=px(8))
            flat_button(box, "Ganti foto profil", lambda: self._choose_customer_photo(account, win),
                        bg=C["chip"], fg=C["text"], font=F(10, "bold"), padx=px(12), pady=px(8)).pack(anchor="w", pady=(px(8), px(12)))
            flat_button(box, "Keluar dari akun", lambda: self._logout_customer(win), bg=C["blue"], fg="white",
                        font=F(10, "bold"), padx=px(14), pady=px(9)).pack(anchor="w")
            flat_button(box, "Tutup", win.destroy, bg=C["chip"], fg=C["text"], font=F(10), padx=px(14), pady=px(8)).pack(anchor="e", pady=(px(14), 0))
            return

        tk.Label(box, text="Gabung Sakinah Mart", font=F(20, "bold"), fg=C["text"], bg=C["panel"]).pack(anchor="w")
        tk.Label(box, text="Daftar untuk mendapatkan bonus anggota baru 100 poin!",
                 font=F(10, "bold"), fg=C["green"], bg=C["panel"], wraplength=px(460), justify="left").pack(anchor="w", pady=(px(5), px(14)))
        variables = {key: tk.StringVar() for key in ("nama", "username", "email", "telepon", "password", "konfirmasi")}
        fields = [("Nama lengkap *", "nama", False), ("Username *", "username", False),
                  ("Email", "email", False), ("Nomor telepon", "telepon", False),
                  ("Kata sandi * (minimal 6 karakter)", "password", True),
                  ("Ulangi kata sandi *", "konfirmasi", True)]
        for label, key, secret in fields:
            tk.Label(box, text=label, font=F(9, "bold"), fg=C["muted"], bg=C["panel"]).pack(anchor="w", pady=(px(5), px(2)))
            entry = styled_entry(box, variables[key], width=44, font=F(10))
            if secret:
                entry.configure(show="•")
            entry.pack(fill="x", ipady=px(3))
        photo_var = tk.StringVar(value="")
        photo_row = tk.Frame(box, bg=C["panel"]); photo_row.pack(fill="x", pady=(px(10), px(8)))
        tk.Label(photo_row, text="Foto profil (opsional)", font=F(9, "bold"), fg=C["muted"], bg=C["panel"]).pack(side="left")
        photo_label = tk.Label(photo_row, text="Belum dipilih", font=F(8), fg=C["muted"], bg=C["panel"])
        photo_label.pack(side="left", padx=px(8))
        def pick_photo():
            path = filedialog.askopenfilename(parent=win, title="Pilih foto profil",
                filetypes=[("Gambar", "*.png *.jpg *.jpeg *.bmp *.gif *.webp"), ("Semua file", "*.*")])
            if path:
                photo_var.set(path); photo_label.configure(text=os.path.basename(path))
        flat_button(photo_row, "Pilih foto…", pick_photo, bg=C["chip"], fg=C["text"], font=F(8, "bold"), padx=px(8), pady=px(5)).pack(side="right")

        def register():
            name = variables["nama"].get().strip()
            username = variables["username"].get().strip().lower()
            password = variables["password"].get()
            if not name or not username or not password:
                messagebox.showwarning("Data wajib", "Nama lengkap, username, dan kata sandi wajib diisi.", parent=win); return
            if len(username) < 3 or not re.match(r"^[a-z0-9_.-]+$", username):
                messagebox.showwarning("Username tidak valid", "Username minimal 3 karakter dan hanya boleh berisi huruf kecil, angka, titik, _ atau -.", parent=win); return
            if any(a.get("username", "").casefold() == username.casefold() for a in self._customer_accounts()):
                messagebox.showwarning("Username digunakan", "Username sudah terdaftar. Silakan gunakan username lain.", parent=win); return
            if len(password) < 6:
                messagebox.showwarning("Kata sandi terlalu pendek", "Kata sandi minimal 6 karakter.", parent=win); return
            if password != variables["konfirmasi"].get():
                messagebox.showwarning("Kata sandi berbeda", "Konfirmasi kata sandi belum cocok.", parent=win); return
            photo_rel = ""
            source = photo_var.get().strip()
            if source:
                try:
                    profile_dir = os.path.join(BASE_DIR, "customer_profiles")
                    os.makedirs(profile_dir, exist_ok=True)
                    ext = os.path.splitext(source)[1].lower()
                    if ext not in (".png", ".jpg", ".jpeg", ".bmp", ".gif", ".webp"):
                        ext = ".png"
                    dest_name = re.sub(r"[^a-zA-Z0-9_.-]", "_", username) + ext
                    dest = os.path.join(profile_dir, dest_name)
                    shutil.copyfile(source, dest)
                    photo_rel = os.path.relpath(dest, BASE_DIR)
                except OSError as exc:
                    messagebox.showerror("Foto gagal disimpan", f"Foto profil tidak dapat disalin: {exc}", parent=win); return
            new_account = {"nama": name, "username": username, "email": variables["email"].get().strip(),
                           "telepon": variables["telepon"].get().strip(), "password_hash": hash_pw(password),
                           "photo": photo_rel, "points": 100, "dibuat": now_str()}
            self.store.customer_accounts.append(new_account)
            self.store.customer_session_username = username
            self.store.log_event(username, "Daftar akun pelanggan", "Bonus anggota baru 100 poin")
            if not self.store.save():
                self.store.customer_accounts.remove(new_account)
                self.store.customer_session_username = ""
                messagebox.showerror("Gagal menyimpan", "Akun belum tersimpan. Periksa izin file aplikasi.", parent=win); return
            win.destroy()
            self._refresh_profile_button()
            messagebox.showinfo("Pendaftaran berhasil", "Akun berhasil dibuat. Kamu mendapatkan bonus 100 poin!", parent=self.app.root)
            self.open_customer_account()
        flat_button(box, "Daftar & dapatkan 100 poin", register, bg=C["gold"], fg="#FFFFFF", font=F(10, "bold"), padx=px(14), pady=px(9)).pack(anchor="e", pady=(px(8), 0))
        tk.Label(box, text="Sudah punya akun?", font=F(9), fg=C["muted"], bg=C["panel"]).pack(anchor="w", pady=(px(12), px(3)))
        login_row = tk.Frame(box, bg=C["panel"]); login_row.pack(fill="x")
        login_user = tk.StringVar(); login_pass = tk.StringVar()
        styled_entry(login_row, login_user, width=18, font=F(9)).pack(side="left", fill="x", expand=True, ipady=px(3))
        pass_entry = styled_entry(login_row, login_pass, width=16, font=F(9)); pass_entry.configure(show="•")
        pass_entry.pack(side="left", fill="x", expand=True, padx=(px(6), 0), ipady=px(3))
        def login_customer():
            u = login_user.get().strip().lower()
            a = next((a for a in self._customer_accounts() if a.get("username", "").casefold() == u), None)
            if not a or a.get("password_hash") != hash_pw(login_pass.get()):
                messagebox.showwarning("Login gagal", "Username atau kata sandi salah.", parent=win); return
            self.store.customer_session_username = u
            self.store.log_event(u, "Login akun pelanggan", "Login berhasil")
            self.store.save(); win.destroy(); self._refresh_profile_button(); self.open_customer_account()
        flat_button(login_row, "Masuk", login_customer, bg=C["blue"], fg="white", font=F(9, "bold"), padx=px(10), pady=px(6)).pack(side="right", padx=(px(6), 0))

    def _choose_customer_photo(self, account, parent):
        path = filedialog.askopenfilename(parent=parent, title="Pilih foto profil",
            filetypes=[("Gambar", "*.png *.jpg *.jpeg *.bmp *.gif *.webp"), ("Semua file", "*.*")])
        if not path:
            return
        try:
            profile_dir = os.path.join(BASE_DIR, "customer_profiles")
            os.makedirs(profile_dir, exist_ok=True)
            ext = os.path.splitext(path)[1].lower()
            if ext not in (".png", ".jpg", ".jpeg", ".bmp", ".gif", ".webp"):
                ext = ".png"
            dest = os.path.join(profile_dir, re.sub(r"[^a-zA-Z0-9_.-]", "_", account["username"]) + ext)
            shutil.copyfile(path, dest)
            account["photo"] = os.path.relpath(dest, BASE_DIR)
            if not self.store.save():
                messagebox.showerror("Gagal menyimpan", "Foto tersimpan tetapi data akun gagal diperbarui.", parent=parent); return
            self._refresh_profile_button()
            messagebox.showinfo("Foto diperbarui", "Foto profil berhasil diperbarui.", parent=parent)
        except OSError as exc:
            messagebox.showerror("Foto gagal disimpan", str(exc), parent=parent)

    def _logout_customer(self, win=None):
        self.store.customer_session_username = ""
        self.store.save()
        if win is not None:
            try: win.destroy()
            except tk.TclError: pass
        self._refresh_profile_button()
        self.show_landing()

    def show_landing(self):
        """Tampilkan beranda di area konten tanpa membuat ulang state pelanggan."""
        for frame in (self.catalog_frame, self.placeholder_frame):
            if frame.winfo_manager(): frame.pack_forget()
        if not self.landing_frame.winfo_manager():
            self.landing_frame.pack(fill="both", expand=True, pady=(px(4), px(8)))
        self._set_customer_active("home", "Beranda")
        self.update_cart_button()

    def show_catalog(self):
        """Tampilkan katalog pada area konten utama; navigasi tetap di sidebar."""
        for frame in (self.landing_frame, self.placeholder_frame):
            if frame.winfo_manager(): frame.pack_forget()
        if not self.catalog_frame.winfo_manager():
            self.catalog_frame.pack(fill="both", expand=True)
        self.only_favorites.set(False)
        self._set_customer_active("catalog", "Katalog Produk")
        self.render_products()

    def toggle_theme(self):
        apply_palette(not STATE["dark"])
        self.store.settings["tema"] = "gelap" if STATE["dark"] else "terang"
        self.store.save()
        self.app.show_customer_home()

    def render_products(self):
        """Render katalog customer dengan kartu konsisten, rapi, dan kontras tinggi."""
        if not hasattr(self, "grid") or not self.grid.winfo_exists():
            return
        C = self._storefront_colors
        for w in self.grid.winfo_children():
            w.destroy()
        q = self.query.get().strip().casefold()
        cat = self.category.get()
        products = []
        for p in self.store.sorted_products(active_only=True):
            searchable = " ".join(str(p.get(k, "")) for k in ("nama", "kode", "kategori")).casefold()
            if q and q not in searchable:
                continue
            if cat != "Semua kategori" and p.get("kategori") != cat:
                continue
            if self.store.stock_of(p["kode"]) <= 0:
                continue
            if self.only_favorites.get() and p["kode"] not in self.favorites:
                continue
            products.append(p)
        mode = self.sort_mode.get()
        if mode == "Nama A–Z": products.sort(key=lambda x: x.get("nama", "").casefold())
        elif mode == "Harga terendah": products.sort(key=lambda x: int(x.get("harga", 0)))
        elif mode == "Harga tertinggi": products.sort(key=lambda x: int(x.get("harga", 0)), reverse=True)
        elif mode == "Stok terbanyak": products.sort(key=lambda x: self.store.stock_of(x["kode"]), reverse=True)
        if hasattr(self, "catalog_summary"):
            self.catalog_summary.configure(text=f"{len(products)} produk tersedia  •  {len(self.favorites)} favorit")
        if not products:
            empty = tk.Frame(self.grid, bg=C["panel"], padx=px(24), pady=px(28),
                             highlightthickness=1, highlightbackground=C["line"])
            empty.pack(fill="x", padx=px(6), pady=px(8))
            tk.Label(empty, text="Belum ada produk yang cocok", font=F(13, "bold"),
                     fg=C["text"], bg=C["panel"]).pack()
            tk.Label(empty, text="Coba kata kunci lain atau ubah filter kategori/favorit.",
                     font=F(9), fg=C["muted"], bg=C["panel"]).pack(pady=(px(5), 0))
            return

        # Lebar grid adaptif: 3 kolom pada jendela desktop lebar, turun ke 2/1 bila sempit.
        self.grid.update_idletasks()
        available = max(self.grid.winfo_width(), px(900))
        cols = 3 if available >= px(1050) else (2 if available >= px(650) else 1)
        for col in range(3):
            self.grid.columnconfigure(col, weight=1 if col < cols else 0, uniform="customer-product")
        for i, p in enumerate(products):
            stock = self.store.stock_of(p["kode"])
            card = tk.Frame(self.grid, bg=C["panel"], highlightthickness=1,
                            highlightbackground=C["line"], bd=0)
            card.grid(row=i // cols, column=i % cols, sticky="nsew",
                      padx=px(6), pady=px(6))
            # Visual produk berbentuk tile berwarna agar emoji hitam tidak mendominasi.
            visual = tk.Frame(card, bg=C["panel2"], height=px(94))
            visual.pack(fill="x", padx=px(10), pady=(px(10), 0))
            visual.pack_propagate(False)
            icon = tk.Canvas(visual, width=px(70), height=px(70), bg=C["panel2"],
                             highlightthickness=0, bd=0)
            icon.pack(side="left", padx=px(12), pady=px(10))
            icon.create_oval(px(5), px(5), px(65), px(65), fill="#DDF0E1", outline=C["line"], width=1)
            icon.create_text(px(35), px(35), text="SM", fill=C["gold"], font=F(17, "bold"))
            fav_text = "★" if p["kode"] in self.favorites else "☆"
            flat_button(visual, fav_text, lambda code=p["kode"]: self.toggle_favorite(code),
                        bg=C["chip"], fg=C["gold"], font=F(12, "bold"),
                        padx=px(9), pady=px(5)).pack(side="right", padx=px(10), pady=px(10), anchor="n")

            content = tk.Frame(card, bg=C["panel"], padx=px(14), pady=px(12))
            content.pack(fill="both", expand=True)
            tk.Label(content, text=p.get("nama", "Produk"), font=F(12, "bold"),
                     fg=C["text"], bg=C["panel"], wraplength=px(300),
                     justify="left", anchor="w").pack(anchor="w", fill="x")
            meta = f"{p.get('kategori', 'Barang')}" + (f" · {p['subkategori']}" if p.get('subkategori') else "") + f"  ·  {stock} {p.get('satuan', 'unit')} tersedia"
            tk.Label(content, text=meta, font=F(8), fg=C["muted"], bg=C["panel"],
                     wraplength=px(300), justify="left").pack(anchor="w", pady=(px(5), 0))
            tk.Label(content, text=rupiah(p.get("harga", 0)), font=F(15, "bold"),
                     fg=C["blue"], bg=C["panel"]).pack(anchor="w", pady=(px(10), px(12)))
            row = tk.Frame(content, bg=C["panel"])
            row.pack(fill="x", side="bottom")
            qty = tk.IntVar(value=1)
            spin = tk.Spinbox(row, from_=1, to=max(1, stock), textvariable=qty,
                              width=5, font=F(9), relief="flat", bd=0,
                              bg="#F7FBF8", fg="#12301D", buttonbackground="#DDEBE0",
                              highlightthickness=1, highlightbackground=C["line"])
            spin.pack(side="left", ipady=px(4))
            flat_button(row, "＋  Tambah", lambda p=p, q=qty: self.add_cart(p, q.get()),
                        bg=C["blue"], fg="white", font=F(9, "bold"),
                        padx=px(13), pady=px(8)).pack(side="right")

    def toggle_favorite(self, code):
        if code in self.favorites: self.favorites.remove(code)
        else: self.favorites.add(code)
        self._refresh_favorites_nav_label()
        self.render_products()

    def toggle_favorites(self):
        self.only_favorites.set(not self.only_favorites.get())
        if self.only_favorites.get():
            self._set_customer_active("favorites", "Favorit Saya")
        else:
            self._set_customer_active("catalog", "Katalog Produk")
        self.render_products()

    def update_cart_button(self):
        count = sum(self.cart.values())
        if hasattr(self, "header_cart_button") and self.header_cart_button.winfo_exists():
            try: self.header_cart_button.configure(text=f"🛒 {count}")
            except tk.TclError: pass

    def track_order(self):
        win = tk.Toplevel(self.app.root)
        win.title("Lacak Pesanan — Sakinah Mart")
        win.configure(bg=self._storefront_colors["bg"])
        win.geometry(f"{px(540)}x{px(350)}")
        win.transient(self.app.root)
        C=self._storefront_colors
        box=tk.Frame(win,bg=C["panel"],padx=px(24),pady=px(22))
        box.pack(fill="both",expand=True,padx=px(16),pady=px(16))
        tk.Label(box,text="Lacak Pesanan",font=F(19,"bold"),fg=C["text"],bg=C["panel"]).pack(anchor="w")
        tk.Label(box,text="Masukkan nomor pesanan yang muncul setelah checkout.",font=F(9),fg=C["muted"],bg=C["panel"]).pack(anchor="w",pady=(px(5),px(14)))
        oid=tk.StringVar()
        styled_entry(box,oid,width=38,font=F(11)).pack(fill="x",ipady=px(6))
        result=tk.Label(box,text="",font=F(10),fg=C["green"],bg=C["panel"],justify="left",wraplength=px(440))
        result.pack(anchor="w",pady=px(14))
        def lookup():
            target=oid.get().strip().casefold()
            order=next((o for o in getattr(self.store,"customer_orders",[]) if str(o.get("id","" )).casefold()==target),None)
            if not target: result.configure(text="Masukkan nomor pesanan terlebih dahulu.",fg="#C62828")
            elif not order: result.configure(text="Pesanan belum ditemukan. Periksa kembali nomor pesanan.",fg="#C62828")
            else:
                result.configure(text=f"Nomor: {order.get('id')}\nTanggal: {order.get('waktu', order.get('tanggal','-'))}\nStatus: {order.get('status','Menunggu konfirmasi')}\nTotal: {rupiah(order.get('total',0))}",fg=C["green"])
        flat_button(box,"Periksa status",lookup,bg=C["gold"],fg="#FFFFFF",font=F(10,"bold"),padx=px(15),pady=px(8)).pack(anchor="e")

    def add_cart(self, product, qty):
        try:
            qty = int(qty)
            if qty < 1:
                raise ValueError
            code = product["kode"]
            new_qty = self.cart.get(code, 0) + qty
            if new_qty > self.store.stock_of(code):
                messagebox.showwarning("Stok tidak cukup", "Jumlah keranjang melebihi stok yang tersedia.", parent=self)
                return
            self.cart[code] = new_qty
            self.update_cart_button()
            Toast.show(self.app.root, f"{product['nama']} ditambahkan ke keranjang")
        except (ValueError, tk.TclError):
            messagebox.showwarning("Jumlah tidak valid", "Masukkan jumlah berupa bilangan bulat positif.", parent=self)

    def show_cart(self):
        win = tk.Toplevel(self.app.root)
        win.title("Keranjang Belanja — Sakinah Mart")
        win.configure(bg=T.BG)
        win.geometry(f"{px(760)}x{px(590)}")
        win.transient(self.app.root)
        outer = tk.Frame(win, bg=T.BG, padx=px(22), pady=px(18))
        outer.pack(fill="both", expand=True)
        tk.Label(outer, text="Keranjang Belanja", font=F(19, "bold"), fg=T.TEXT, bg=T.BG).pack(anchor="w")
        listbox = tk.Frame(outer, bg=T.BG)
        listbox.pack(fill="both", expand=True, pady=px(12))
        total_var = tk.StringVar()
        rows = {}
        def refresh():
            for w in listbox.winfo_children(): w.destroy()
            total = 0
            for code, qty in list(self.cart.items()):
                p = self.store.products.get(code)
                if not p:
                    self.cart.pop(code, None); continue
                line = int(p.get("harga", 0)) * qty; total += line
                row = tk.Frame(listbox, bg=T.CARD, padx=px(10), pady=px(8))
                row.pack(fill="x", pady=px(3))
                tk.Label(row, text=f"{p['nama']}  × {qty}", bg=T.CARD, fg=T.TEXT, font=F(10, "bold")).pack(side="left")
                tk.Label(row, text=rupiah(line), bg=T.CARD, fg=T.TEXT, font=F(10)).pack(side="right", padx=px(10))
                flat_button(row, "Hapus", lambda c=code: (self.cart.pop(c, None), refresh()), bg=T.DANGER_SOFT,
                            fg=T.DANGER, font=F(8, "bold"), padx=px(8), pady=px(4)).pack(side="right")
            total_var.set("Total pesanan: " + rupiah(total))
            self.update_cart_button()
        refresh()
        tk.Label(outer, textvariable=total_var, font=F(15, "bold"), fg=T.PRIMARY, bg=T.BG).pack(anchor="e", pady=px(8))
        buttons = tk.Frame(outer, bg=T.BG); buttons.pack(fill="x")
        flat_button(buttons, "Lanjut Checkout", lambda: self.checkout(win), bg=T.PRIMARY, fg="white",
                    font=F(10, "bold"), padx=px(16), pady=px(9)).pack(side="right")
        flat_button(buttons, "Tutup", win.destroy, bg=T.CHIP, fg=T.TEXT, font=F(10),
                    padx=px(16), pady=px(9)).pack(side="right", padx=px(8))

    def checkout(self, parent):
        if not self.cart:
            messagebox.showinfo("Keranjang kosong", "Tambahkan produk sebelum checkout.", parent=parent); return
        win = tk.Toplevel(self.app.root)
        win.title("Checkout Pesanan")
        win.configure(bg=T.BG); win.geometry(f"{px(520)}x{px(500)}"); win.transient(parent)
        box = tk.Frame(win, bg=T.CARD, padx=px(24), pady=px(22)); box.pack(fill="both", expand=True, padx=px(16), pady=px(16))
        tk.Label(box, text="Data Pemesan", font=F(18, "bold"), fg=T.TEXT, bg=T.CARD).pack(anchor="w", pady=(0, px(14)))
        name = tk.StringVar(); phone = tk.StringVar(); address = tk.StringVar(); notes = tk.StringVar()
        fields = [("Nama pemesan *", name), ("Nomor kontak", phone), ("Alamat / lokasi pengambilan *", address), ("Catatan (opsional)", notes)]
        for label, var in fields:
            tk.Label(box, text=label, font=F(9, "bold"), fg=T.TEXT, bg=T.CARD).pack(anchor="w", pady=(px(7), px(3)))
            styled_entry(box, var, width=40, font=F(10)).pack(fill="x", ipady=px(5))
        tk.Label(box, text="Pesanan dicatat sebagai pesanan baru. Pembayaran tidak diproses di aplikasi ini.",
                 font=F(8), fg=T.MUTED, bg=T.CARD, wraplength=px(440), justify="left").pack(anchor="w", pady=px(12))
        def submit():
            nm, addr = name.get().strip(), address.get().strip()
            if not nm or not addr:
                messagebox.showwarning("Data belum lengkap", "Nama dan alamat/lokasi pengambilan wajib diisi.", parent=win); return
            lines = []
            total = 0
            for code, qty in self.cart.items():
                p = self.store.products.get(code)
                if not p or not p.get("aktif", True) or self.store.stock_of(code) < qty:
                    messagebox.showwarning("Stok berubah", f"Stok {p.get('nama', code) if p else code} tidak lagi mencukupi. Periksa keranjang.", parent=win)
                    self.app.show_customer_home(); return
                lines.append({"kode": code, "nama": p["nama"], "jumlah": qty, "harga": int(p.get("harga", 0)), "subtotal": int(p.get("harga", 0))*qty})
                total += int(p.get("harga", 0))*qty
            oid = "CUS-" + dt.datetime.now().strftime("%Y%m%d-%H%M%S-") + str(random.randint(100, 999))
            order = {"id": oid, "waktu": now_str(), "tanggal": today_iso(), "nama": nm, "kontak": phone.get().strip(),
                     "alamat": addr, "catatan": notes.get().strip(), "items": lines, "total": total,
                     "status": "Menunggu konfirmasi", "sumber": "Etalase pelanggan"}
            if not hasattr(self.store, "customer_orders"):
                self.store.customer_orders = []
            self.store.customer_orders.append(order)
            self.store.log_event("Pelanggan", "Pesanan pelanggan dibuat", f"{oid}, {len(lines)} jenis barang, {total}")
            if not self.store.save():
                self.store.customer_orders.pop()
                messagebox.showerror("Gagal menyimpan", "Pesanan belum tersimpan. Periksa lokasi dan izin file data.", parent=win); return
            self.cart.clear(); win.destroy(); parent.destroy()
            messagebox.showinfo("Pesanan tercatat", f"Pesanan berhasil dicatat.\nNomor pesanan: {oid}\nTotal: {rupiah(total)}\n\nStaf akan mengonfirmasi pesananmu. Pantau statusnya di menu Pesanan Saya.", parent=self.app.root)
            self.app.show_customer_home()
        flat_button(box, "Konfirmasi Pesanan", submit, bg=T.PRIMARY, fg="white", font=F(10, "bold"),
                    padx=px(14), pady=px(9)).pack(anchor="e", pady=(px(10), 0))


# Tambahkan koleksi pesanan pelanggan tanpa mengubah skema data lama.
_store_apply_data_original = Store.apply_data
_store_to_dict_original = Store.to_dict

def _store_apply_data_customer(self, data):
    _store_apply_data_original(self, data)
    self.customer_orders = data.get("customer_orders", [])
    self.customer_accounts = data.get("customer_accounts", [])
    self.customer_session_username = data.get("customer_session_username", "")


def _store_to_dict_customer(self):
    data = _store_to_dict_original(self)
    data["customer_orders"] = getattr(self, "customer_orders", [])
    data["customer_accounts"] = getattr(self, "customer_accounts", [])
    data["customer_session_username"] = getattr(self, "customer_session_username", "")
    return data

Store.apply_data = _store_apply_data_customer
Store.to_dict = _store_to_dict_customer

# Lapisan akses: halaman awal adalah etalase publik, bukan formulir login.
def _app_show_customer_home(self):
    # Etalase pelanggan memakai tema terang Sakinah (putih & hijau); tidak bergantung pada nilai tema JSON.
    apply_palette(False)
    self.clear_root()
    self.customer_home = CustomerStorefront(self.root, self)
    self.customer_home.pack(fill="both", expand=True)


def _app_show_staff_login(self):
    """Tampilkan pilihan peran dahulu, baru formulir login yang sesuai."""
    self.clear_root()
    panel = tk.Frame(self.root, bg=T.BG)
    panel.pack(fill="both", expand=True)
    head = tk.Frame(panel, bg=T.CARD, padx=px(20), pady=px(12))
    head.pack(fill="x")
    flat_button(head, "← Kembali ke beranda", self.show_login, bg=T.CHIP, fg=T.TEXT,
                font=F(9, "bold"), padx=px(12), pady=px(7)).pack(side="left")
    tk.Label(head, text="Login Pengelola", font=F(16, "bold"), bg=T.CARD, fg=T.TEXT).pack(side="left", padx=px(18))
    center = tk.Frame(panel, bg=T.BG)
    center.pack(expand=True)
    tk.Label(center, text="Masuk sebagai", font=F(23, "bold"), fg=T.TEXT, bg=T.BG).pack(pady=(0, px(8)))
    tk.Label(center, text="Pilih jenis akun untuk melanjutkan.", font=F(10), fg=T.MUTED, bg=T.BG).pack(pady=(0, px(22)))

    def open_role_login(role):
        # Saat formulir login dibuka, hilangkan header ganda di bagian paling atas.
        for widget in panel.winfo_children():
            widget.destroy()
        login_host = tk.Frame(panel, bg=T.BG)
        login_host.pack(fill="both", expand=True)
        role_head = tk.Frame(login_host, bg=T.BG)
        role_head.pack(fill="x", padx=px(24), pady=(px(10), 0))
        flat_button(role_head, "← Kembali ke beranda", self.show_login,
                    bg=T.CHIP, fg=T.TEXT, font=F(9, "bold"), padx=px(12), pady=px(7)).pack(side="left")
        tk.Label(role_head, text=f"Login {role}", font=F(15, "bold"), fg=T.TEXT, bg=T.BG).pack(side="left", padx=px(12))
        login = LoginPage(login_host, self)
        login.pack(fill="both", expand=True)
        login.expected_role = role
        login.user_var.set("staf" if role == "Staf" else "admin")
        original_submit = login.submit
        def submit_role(event=None):
            user = self.store.find_user(login.user_var.get())
            if user and user.get("role") != role:
                login.msg.configure(text=f"Akun ini bukan akun {role}.")
                login.pwd_var.set("")
                return
            return original_submit(event)
        login.submit = submit_role
        login.entry_pwd.bind("<Return>", submit_role)
        login.btn.configure(command=submit_role)

    choices = tk.Frame(center, bg=T.BG)
    choices.pack()
    flat_button(choices, "Admin", lambda: open_role_login("Admin"), bg=T.PRIMARY,
                fg="white", font=F(12, "bold"), padx=px(38), pady=px(18)).pack(side="left", padx=px(10))
    flat_button(choices, "Staff", lambda: open_role_login("Staf"), bg=T.SIDEBAR,
                fg="white", font=F(12, "bold"), padx=px(38), pady=px(18)).pack(side="left", padx=px(10))

App.show_login = _app_show_customer_home
App.show_customer_home = _app_show_customer_home
App.show_staff_login = _app_show_staff_login

def rupiah(value):
    """Format angka menjadi mata uang Rupiah untuk etalase pelanggan."""
    try:
        amount = float(value or 0)
    except (TypeError, ValueError):
        amount = 0.0
    return "Rp " + f"{amount:,.0f}".replace(",", ".")


# Muat preferensi tema dan jalankan setelah seluruh lapisan UI dimuat.
# Startup sengaja diletakkan di akhir file agar seluruh override UI terpasang.

# Beranda publik aplikasi: layar penuh tanpa sidebar/header customer.
def _app_show_role_landing(self):
    """Beranda publik tanpa sidebar; CTA Jelajahi Produk baru memasuki area customer."""
    self.clear_root()
    apply_palette(False)
    # Tiga unsur warna Sakinah: hijau tua #064E26 (teks/penegas), hijau logo #0B9A4A, hijau limau #A6C81E.
    C = {"bg": "#F6FAF3", "panel": "#FFFFFF", "panel2": "#EAF6EC",
         "line": "#D5E6D6", "text": "#064E26", "muted": "#4F6B58",
         "gold": "#087A3A", "green": "#0B9A4A", "blue": "#064E26", "lime": "#A6C81E"}
    root = self.root
    page = tk.Frame(root, bg=C["bg"])
    page.pack(fill="both", expand=True)
    GradientCanvas(page, ["#064E26", "#0B9A4A", "#A6C81E"], height=px(6)).pack(side="top", fill="x")

    # Header publik sederhana, bukan header area customer.
    top = tk.Frame(page, bg=C["bg"], padx=px(28), pady=px(18))
    top.pack(fill="x")
    brand = tk.Frame(top, bg=C["bg"])
    brand.pack(side="left", fill="x", expand=True)
    _landing_logo = sakinah_logo("clean", px(240))
    brand._logo = _landing_logo
    if _landing_logo:
        tk.Label(brand, image=_landing_logo, bg=C["bg"]).pack(anchor="w")
    else:
        tk.Label(brand, text="◉  Sakinah Mart", font=F(21, "bold"), fg=C["text"],
                 bg=C["bg"]).pack(anchor="w")
    tk.Label(brand, text="Lengkap, Murah dan Bersahabat", font=F(9, "bold"), fg=C["green"],
             bg=C["bg"]).pack(anchor="w", pady=(px(3), 0))
    flat_button(top, "♙  Akun / Daftar", lambda: open_customer_account_from_landing(),
                bg=C["panel2"], fg=C["gold2"] if "gold2" in C else C["gold"],
                font=F(9, "bold"), padx=px(12), pady=px(9)).pack(side="right", padx=(px(8), 0))
    flat_button(top, "♙  Login Pengelola →", self.show_staff_login,
                bg=C["blue"], fg="white", font=F(9, "bold"),
                padx=px(12), pady=px(9)).pack(side="right")

    # Area hero mengikuti identitas visual halaman beranda awal.
    content = tk.Frame(page, bg=C["bg"])
    content.pack(fill="both", expand=True, padx=px(28), pady=(px(8), px(16)))
    social = tk.Frame(content, bg=C["bg"])
    social.pack(fill="x", padx=px(8), pady=(px(2), px(14)))
    tk.Label(social, text="Ikuti kami", font=F(9, "bold"), fg=C["text"],
             bg=C["bg"]).pack(side="left", padx=(0, px(14)))
    for handle in ("@alifathonii", "@auliaadyllc"):
        tk.Label(social, text="◎  " + handle, font=F(9, "bold"), fg=C["muted"],
                 bg=C["bg"]).pack(side="left", padx=(0, px(14)))
    tk.Label(social, text="© Sakinah Mart", font=F(8), fg=C["muted"],
             bg=C["bg"]).pack(side="right")

    hero = tk.Frame(content, bg=C["panel"], highlightthickness=1,
                    highlightbackground=C["line"])
    hero.pack(fill="both", expand=True, padx=px(10), pady=(0, px(16)))
    # Sisi kanan dibiarkan lapang sebagai area visual/hero, tanpa mengubah logika produk.
    hero.grid_columnconfigure(0, weight=5)
    hero.grid_columnconfigure(1, weight=4)
    hero.grid_rowconfigure(0, weight=1)
    copy = tk.Frame(hero, bg=C["panel"], padx=px(28), pady=px(26))
    copy.grid(row=0, column=0, sticky="nsew")
    eyebrow = tk.Frame(copy, bg=C["panel"])
    eyebrow.pack(anchor="w", pady=(px(4), px(18)))
    tk.Label(eyebrow, text="✦", font=F(11, "bold"), fg=C["lime"], bg=C["panel"]).pack(side="left")
    tk.Label(eyebrow, text="  SAKINAH MART   /   MINIMARKET", font=F(10, "bold"),
             fg=C["green"], bg=C["panel"]).pack(side="left")
    tk.Label(copy, text="Lengkap, Murah", font=F(31, "bold"), fg=C["text"],
             bg=C["panel"], anchor="w").pack(anchor="w")
    tk.Label(copy, text="dan Bersahabat.", font=F(31, "bold"), fg=C["green"],
             bg=C["panel"], anchor="w", wraplength=px(560), justify="left").pack(anchor="w", pady=(0, px(10)))
    GradientCanvas(copy, ["#064E26", "#0B9A4A", "#A6C81E"], width=px(96), height=px(5)).pack(
        anchor="w", pady=(0, px(16)))
    tk.Label(copy, text="Temukan kebutuhan harian keluarga Anda.\nPilih produk, atur jumlah, lalu kirim pesanan dengan mudah.",
             font=F(10), fg=C["muted"], bg=C["panel"], justify="left",
             anchor="w").pack(anchor="w", pady=(0, px(22)))

    def enter_customer_catalog():
        self.show_customer_home()
        # Area customer baru dibuat setelah CTA ditekan; langsung arahkan ke katalog.
        if hasattr(self, "customer_home") and self.customer_home.winfo_exists():
            self.customer_home.show_catalog()

    flat_button(copy, "▣  Jelajahi Produk   →", enter_customer_catalog,
                bg=C["gold"], fg="#FFFFFF", font=F(11, "bold"),
                padx=px(18), pady=px(12)).pack(anchor="w")
    visual = tk.Canvas(hero, bg=C["panel"], bd=0, highlightthickness=0)
    visual.grid(row=0, column=1, sticky="nsew")
    _last = {"size": None}

    def paint_public_visual(event=None):
        w = max(visual.winfo_width(), px(260))
        h = max(visual.winfo_height(), px(260))
        if _last["size"] == (w, h):
            return
        _last["size"] = (w, h)
        visual.delete("all")
        visual._photo = storefront_photo(w, h, C["panel"])
        if visual._photo is not None:
            if PIL_OK:
                visual.create_image(0, 0, image=visual._photo, anchor="nw")
            else:  # tanpa Pillow: gambar siap-pakai dirapatkan ke kanan
                visual.create_image(w, h // 2, image=visual._photo, anchor="e")
        else:
            visual._logo = sakinah_logo("clean", px(240))
            if visual._logo:
                visual.create_image(w * 0.55, h * 0.45, image=visual._logo)
        # garis gradasi tipis di tepi bawah foto
        cols = gradient_colors(["#064E26", "#0B9A4A", "#A6C81E"], 60)
        seg = w / float(len(cols))
        for i, col in enumerate(cols):
            visual.create_rectangle(i * seg, h - px(5), (i + 1) * seg + 1, h, fill=col, outline="")
    visual.bind("<Configure>", paint_public_visual)

    features = tk.Frame(content, bg=C["bg"])
    features.pack(fill="x", padx=px(20), pady=(0, px(8)))
    for icon, title, desc in [
        ("◇", "Pilihan Berkualitas", "Barang kebutuhan lengkap untuk Anda"),
        ("↗", "Pemesanan Praktis", "Mudah, cepat, dan aman"),
        ("✦", "Sakinah Mart", "Harga bersahabat, belanja nyaman")]:
        cell = tk.Frame(features, bg=C["bg"], padx=px(12), pady=px(6))
        cell.pack(side="left", fill="x", expand=True)
        tk.Label(cell, text=icon, font=F(18, "bold"), fg={"◇": C["green"], "↗": "#8DB11A", "✦": C["text"]}.get(icon, C["gold"]),
                 bg=C["bg"]).pack(side="left", padx=(0, px(12)))
        texts = tk.Frame(cell, bg=C["bg"]); texts.pack(side="left", anchor="w")
        tk.Label(texts, text=title, font=F(9, "bold"), fg=C["text"], bg=C["bg"]).pack(anchor="w")
        tk.Label(texts, text=desc, font=F(8), fg=C["muted"], bg=C["bg"]).pack(anchor="w", pady=(px(3), 0))

    def open_customer_account_from_landing():
        # Login/daftar dibuka sebagai jendela akun; layar publik tetap tanpa sidebar.
        self.show_customer_home()
        if hasattr(self, "customer_home") and self.customer_home.winfo_exists():
            self.customer_home.open_customer_account()

App.show_login = _app_show_role_landing


def _app_open_role_login(self, role):
    """Form login layar penuh untuk role yang dipilih, tanpa sidebar customer."""
    self.clear_root()
    apply_palette(False)
    C = {"bg": "#F5FAF1", "panel": "#FFFFFF", "text": "#12301D", "muted": "#5C7766", "chip": "#E3F2E6", "blue": "#2A8F5A"}
    page = tk.Frame(self.root, bg=C["bg"]); page.pack(fill="both", expand=True)
    header = tk.Frame(page, bg=C["bg"], padx=px(24), pady=px(18)); header.pack(fill="x")
    flat_button(header, "← Kembali ke pilihan akun", self.show_login, bg=C["chip"], fg=C["text"],
                font=F(9, "bold"), padx=px(12), pady=px(7)).pack(side="left")
    tk.Label(header, text=f"Login {role}", font=F(16, "bold"), fg=C["text"], bg=C["bg"]).pack(side="left", padx=px(16))
    host = tk.Frame(page, bg=C["bg"]); host.pack(fill="both", expand=True)
    login = LoginPage(host, self); login.pack(fill="both", expand=True)
    login.expected_role = role
    original_submit = login.submit
    def submit_role(event=None):
        user = self.store.find_user(login.user_var.get())
        expected = "Staf" if role.casefold() == "staf" else "Admin"
        if user and str(user.get("role", "")).casefold() != expected.casefold():
            login.msg.configure(text=f"Akun ini bukan akun {role}.")
            login.pwd_var.set("")
            return
        return original_submit(event)
    login.submit = submit_role
    login.entry_pwd.bind("<Return>", submit_role)
    login.btn.configure(command=submit_role)


# ==============================================================================
# SNACK CATCHER + SISTEM VOUCHER PELANGGAN
# Ditambahkan sebagai lapisan kompatibel; tidak mengganti skema inventori lama.
# ==============================================================================
import uuid as _snack_uuid

_store_apply_data_game_original = Store.apply_data
_store_to_dict_game_original = Store.to_dict

def _store_apply_data_game(self, data):
    _store_apply_data_game_original(self, data)
    self.snack_catcher_sessions = data.get("snack_catcher_sessions", [])

def _store_to_dict_game(self):
    data = _store_to_dict_game_original(self)
    data["snack_catcher_sessions"] = getattr(self, "snack_catcher_sessions", [])
    return data

Store.apply_data = _store_apply_data_game
Store.to_dict = _store_to_dict_game


def _sb_customer_vouchers(self, account=None):
    account = account or self._current_customer()
    if not account:
        return []
    if not isinstance(account.get("vouchers"), list):
        account["vouchers"] = []
    return account["vouchers"]


def _sb_points_page(self):
    C = self._storefront_colors
    for frame in (self.landing_frame, self.catalog_frame, self.placeholder_frame):
        if frame.winfo_manager(): frame.pack_forget()
    for child in self.placeholder_frame.winfo_children(): child.destroy()
    self.placeholder_frame.pack(fill="both", expand=True, padx=px(18), pady=px(16))
    self._set_customer_active("points", "Poin & Voucher")
    account = self._current_customer()
    if not account:
        tk.Label(self.placeholder_frame, text="Poin & Voucher", font=F(21, "bold"), fg=C["text"], bg=C["bg"]).pack(anchor="w", pady=(px(10), px(8)))
        tk.Label(self.placeholder_frame, text="Masuk atau daftar terlebih dahulu untuk bermain Kurir Sakinah Express dan menyimpan voucher ke akunmu.", font=F(10), fg=C["muted"], bg=C["bg"], wraplength=px(700), justify="left").pack(anchor="w", pady=(0, px(12)))
        flat_button(self.placeholder_frame, "Masuk / Daftar", self.open_customer_account, bg=C["gold"], fg="#FFFFFF", font=F(10, "bold"), padx=px(14), pady=px(9)).pack(anchor="w")
        return

    vouchers = _sb_customer_vouchers(self, account)
    available = [v for v in vouchers if v.get("status") == "available" and v.get("expires_at", "9999-12-31")[:10] >= today_iso()]
    used = [v for v in vouchers if v.get("status") == "used"]
    expired = [v for v in vouchers if v.get("status") == "available" and v.get("expires_at", "")[:10] < today_iso()]
    tk.Label(self.placeholder_frame, text="Poin & Voucher", font=F(21, "bold"), fg=C["text"], bg=C["bg"]).pack(anchor="w", pady=(px(4), px(5)))
    tk.Label(self.placeholder_frame, text="Kumpulkan voucher diskon dengan bermain simulasi mengemudi Kurir Sakinah Express. Maksimal diskon 15% per transaksi.", font=F(10), fg=C["muted"], bg=C["bg"], wraplength=px(850), justify="left").pack(anchor="w", pady=(0, px(14)))
    cards = tk.Frame(self.placeholder_frame, bg=C["bg"]); cards.pack(fill="x", pady=(0, px(14)))
    for value, title, color in [(f"{int(account.get('points', 100))} poin", "Saldo poin", C["gold"]), (f"{len(available)} voucher", "Voucher aktif", C["green"]), (f"{len(used)} voucher", "Sudah digunakan", C["blue"])]:
        card = tk.Frame(cards, bg=C["panel"], padx=px(16), pady=px(13), highlightthickness=1, highlightbackground=C["line"])
        card.pack(side="left", fill="x", expand=True, padx=(0, px(10)))
        tk.Label(card, text=value, font=F(17, "bold"), fg=color, bg=C["panel"]).pack(anchor="w")
        tk.Label(card, text=title, font=F(9), fg=C["muted"], bg=C["panel"]).pack(anchor="w", pady=(px(3), 0))
    game = tk.Frame(self.placeholder_frame, bg=C["panel"], padx=px(18), pady=px(16), highlightthickness=1, highlightbackground=C["line"])
    game.pack(fill="x", pady=(0, px(14)))
    tk.Label(game, text="Kurir Sakinah Express (Simulasi Motor 2D HD)", font=F(15, "bold"), fg=C["text"], bg=C["panel"]).pack(anchor="w")
    tk.Label(game, text="Kendarai motor kurir Sakinah mengantarkan pesanan belanjaan selama 45 detik! Kumpulkan paket & paket VIP, salip kendaraan lain (near miss combo), dan hindari lubang jalan. Biaya 10 poin per ronde. Skor minimal 50 untuk menang dan memperoleh voucher diskon 1%.", font=F(9), fg=C["muted"], bg=C["panel"], wraplength=px(850), justify="left").pack(anchor="w", pady=(px(6), px(12)))
    flat_button(game, "Mulai Mengemudi Motor  ·  10 poin", lambda: _sb_open_game(self), bg=C["gold"], fg="#FFFFFF", font=F(10, "bold"), padx=px(15), pady=px(9)).pack(anchor="w")
    section = tk.Frame(self.placeholder_frame, bg=C["panel"], padx=px(16), pady=px(14), highlightthickness=1, highlightbackground=C["line"])
    section.pack(fill="x")
    tk.Label(section, text="Voucher Saya", font=F(13, "bold"), fg=C["text"], bg=C["panel"]).pack(anchor="w", pady=(0, px(8)))
    if not vouchers:
        tk.Label(section, text="Belum ada voucher. Menangkan permainan untuk mendapatkan voucher diskon 1%.", font=F(9), fg=C["muted"], bg=C["panel"]).pack(anchor="w")
    else:
        for v in sorted(vouchers, key=lambda item: item.get("created_at", ""), reverse=True):
            status = v.get("status", "available")
            if status == "available" and v.get("expires_at", "9999-12-31")[:10] < today_iso(): status = "expired"
            line = tk.Frame(section, bg=C["chip"], padx=px(10), pady=px(8)); line.pack(fill="x", pady=px(3))
            left = tk.Frame(line, bg=C["chip"]); left.pack(side="left", fill="x", expand=True)
            tk.Label(left, text=f"Diskon {int(v.get('discount_percent', 1))}%  ·  {v.get('code', 'SAKINAH-VOUCHER')}", font=F(9, "bold"), fg=C["text"], bg=C["chip"]).pack(anchor="w")
            tk.Label(left, text=f"Min. belanja {rupiah(int(v.get('minimum_purchase', 0)))}  ·  berlaku sampai {str(v.get('expires_at', '-'))[:10]}", font=F(8), fg=C["muted"], bg=C["chip"]).pack(anchor="w", pady=(px(2), 0))
            status_label = {"available": "Siap digunakan", "used": "Sudah digunakan", "expired": "Kedaluwarsa"}.get(status, status.title())
            tk.Label(line, text=status_label, font=F(8, "bold"), fg=C["green"] if status == "available" else C["muted"], bg=C["chip"]).pack(side="right", padx=(px(8), 0))


def _sb_finalize_game(storefront, account, session, score, win=None):
    """Menyelesaikan sesi game, mencatat skor, dan menerbitkan voucher jika menang."""
    score = max(0, int(score))
    session["score"] = score
    session["finished_at"] = now_str()
    won = score >= 50
    voucher = None
    if won:
        # Maksimal satu hadiah untuk satu session_id; session_id unik mencegah klaim ganda.
        account_vouchers = _sb_customer_vouchers(storefront, account)
        if not any(v.get("game_session_id") == session["session_id"] for v in account_vouchers):
            voucher_id = "SMV-" + _snack_uuid.uuid4().hex[:12].upper()
            code = "SM-" + _snack_uuid.uuid4().hex[:8].upper()
            expires = (dt.date.today() + dt.timedelta(days=7)).isoformat()
            voucher = {
                "voucher_id": voucher_id, "code": code, "discount_percent": 1, "minimum_purchase": 0,
                "status": "available", "created_at": now_str(), "expires_at": expires,
                "game_session_id": session["session_id"]
            }
            account_vouchers.append(voucher)
            session["voucher_id"] = voucher_id
        session["status"] = "completed"
    else:
        session["status"] = "completed_no_reward"

    if not storefront.store.save():
        if voucher and voucher in _sb_customer_vouchers(storefront, account):
            _sb_customer_vouchers(storefront, account).remove(voucher)
            session["voucher_id"] = None
        session["status"] = "save_failed"
        try: storefront.store.save()
        except Exception: pass
        messagebox.showerror("Gagal menyimpan hasil", "Hasil permainan tidak dapat disimpan. Tidak ada voucher yang dikonfirmasi.", parent=storefront.app.root)

    if win is not None:
        try: win.destroy()
        except Exception: pass

    storefront._refresh_profile_button()
    storefront.show_placeholder("points")
    if session.get("status") == "save_failed":
        return

    if won and voucher:
        messagebox.showinfo("Menang! Voucher diperoleh", f"Skor: {score}\nKamu memenangkan voucher diskon 1%!\nKode: {voucher['code']}\nBerlaku sampai {expires}.\n\nVoucher tersimpan di Poin & Voucher.", parent=storefront.app.root)
    elif won:
        messagebox.showinfo("Permainan selesai", f"Skor: {score}. Sesi ini sudah pernah mengklaim hadiah; voucher baru tidak diterbitkan.", parent=storefront.app.root)
    else:
        messagebox.showinfo("Coba lagi besok", f"Skor akhir: {score}. Kamu membutuhkan skor minimal 50 untuk memenangkan voucher 1%.", parent=storefront.app.root)


def _sb_abort_game(win, storefront, session):
    # Sesi yang sudah dibayar tetap tercatat dan dihitung dalam batas harian, tetapi tidak memberi hadiah.
    session["status"] = "abandoned"
    session["finished_at"] = now_str()
    try: storefront.store.save()
    except Exception: pass
    if win is not None:
        try: win.destroy()
        except tk.TclError: pass
    storefront._refresh_profile_button()


def _sb_open_game_pygame(storefront, account, session):
    """Versi Pygame: Simulasi Menyetir Motor Kurir Sakinah 2D HD (60 FPS, lalu lintas, klakson, partikel, near-miss)."""
    try:
        pygame.init()
        pygame.font.init()
    except Exception:
        return _sb_open_game_tkinter(storefront, account, session)

    W, H = 840, 620
    try:
        screen = pygame.display.set_mode((W, H))
        pygame.display.set_caption("Kurir Sakinah Express — Simulasi Menyetir Motor 2D (Pygame HD)")
    except Exception:
        return _sb_open_game_tkinter(storefront, account, session)

    clock = pygame.time.Clock()

    def get_font(size, bold=False):
        for name in ("Segoe UI", "Inter", "Helvetica", "Arial"):
            try:
                return pygame.font.SysFont(name, size, bold=bold)
            except Exception:
                continue
        return pygame.font.Font(None, size)

    font_title = get_font(21, bold=True)
    font_speed = get_font(28, bold=True)
    font_bold = get_font(16, bold=True)
    font_reg = get_font(13, bold=False)
    font_small = get_font(11, bold=False)
    font_pop = get_font(18, bold=True)

    C_GRASS = (46, 117, 58)
    C_SIDEWALK = (165, 175, 168)
    C_ROAD = (35, 38, 36)
    C_WHITE = (245, 245, 245)
    C_YELLOW = (245, 195, 35)
    C_RED = (215, 45, 45)
    C_DARK = (6, 99, 50)
    C_GREEN = (11, 154, 74)
    C_LIME = (166, 200, 30)
    C_GOLD = (235, 165, 20)
    C_HEADLIGHT = (255, 255, 210, 45)
    C_HORN_WAVE = (255, 225, 80, 160)

    ROAD_L = 190
    ROAD_R = 650
    ROAD_W = ROAD_R - ROAD_L
    LANE_W = ROAD_W / 3.0
    lane_centers = [ROAD_L + LANE_W * 0.5, ROAD_L + LANE_W * 1.5, ROAD_L + LANE_W * 2.5]

    player_x = lane_centers[1]
    player_y = float(H - 130)
    bike_w, bike_h = 36, 76
    speed_kmh = 55.0
    min_speed = 28.0
    max_speed = 110.0
    lean_angle = 0.0
    horn_timer = 0.0

    road_scroll = 0.0
    trees = [{"y": float(i * 110), "side": (i % 2 == 0), "type": (i % 3)} for i in range(8)]
    traffic = []
    packages = []
    hazards = []
    particles = []
    floating_texts = []

    score = 0
    delivered_count = 0
    combo = 0
    duration = 45.0
    time_left = duration
    traffic_spawn_cd = 1.0
    pkg_spawn_cd = 1.2
    hazard_spawn_cd = 3.5
    shake_timer = 0.0
    aborted = False

    CAR_MODELS = [
        {"name": "Sedan Biru", "w": 48, "h": 86, "color": (35, 110, 195), "roof": (25, 85, 155), "spd": 42},
        {"name": "Sedan Merah", "w": 48, "h": 86, "color": (195, 45, 45), "roof": (150, 30, 30), "spd": 48},
        {"name": "Angkot Kuning", "w": 52, "h": 94, "color": (230, 175, 25), "roof": (190, 140, 15), "spd": 36},
        {"name": "Pickup Box", "w": 52, "h": 100, "color": (235, 240, 235), "roof": (11, 154, 74), "spd": 40},
    ]

    running = True
    while running and time_left > 0:
        dt = clock.tick(60) / 1000.0
        if dt > 0.08:
            dt = 0.08
        time_left = max(0.0, time_left - dt)
        if shake_timer > 0:
            shake_timer -= dt
        if horn_timer > 0:
            horn_timer -= dt

        traffic_spawn_cd -= dt
        pkg_spawn_cd -= dt
        hazard_spawn_cd -= dt

        try:
            storefront.app.root.update_idletasks()
        except Exception:
            pass

        honk_pressed = False
        for event in pygame.event.get():
            if event.type == pygame.QUIT:
                aborted = True
                running = False
            elif event.type == pygame.KEYDOWN:
                if event.key == pygame.K_ESCAPE:
                    aborted = True
                    running = False
                elif event.key == pygame.K_SPACE:
                    honk_pressed = True
                    horn_timer = 0.45

        if not running:
            break

        keys = pygame.key.get_pressed()
        is_gas = keys[pygame.K_UP] or keys[pygame.K_w]
        is_brake = keys[pygame.K_DOWN] or keys[pygame.K_s]
        is_left = keys[pygame.K_LEFT] or keys[pygame.K_a]
        is_right = keys[pygame.K_RIGHT] or keys[pygame.K_d]

        if is_gas:
            speed_kmh = min(max_speed, speed_kmh + 46.0 * dt)
        elif is_brake:
            speed_kmh = max(min_speed, speed_kmh - 75.0 * dt)
        else:
            target_cruise = 55.0
            if speed_kmh > target_cruise:
                speed_kmh = max(target_cruise, speed_kmh - 18.0 * dt)
            elif speed_kmh < target_cruise:
                speed_kmh = min(target_cruise, speed_kmh + 22.0 * dt)

        steer_dir = 0
        target_lean = 0.0
        if is_left:
            steer_dir -= 1
            target_lean = -14.0
        if is_right:
            steer_dir += 1
            target_lean = 14.0

        lean_angle += (target_lean - lean_angle) * min(1.0, 14.0 * dt)

        lateral_speed = 310.0 * (0.6 + 0.4 * (speed_kmh / 60.0))
        player_x += steer_dir * lateral_speed * dt
        player_x = max(ROAD_L + 20, min(ROAD_R - 20, player_x))

        road_speed_px = speed_kmh * 7.4
        road_scroll = (road_scroll + road_speed_px * dt) % 80.0

        for t in trees:
            t["y"] += road_speed_px * dt
            if t["y"] > H + 80:
                t["y"] = -80
                t["side"] = random.choice([True, False])
                t["type"] = random.randint(0, 2)

        if honk_pressed:
            for car in traffic:
                if abs(car["x"] - player_x) < 70 and 0 < (player_y - car["y"]) < 220:
                    car["shifting"] = -1 if car["x"] > (ROAD_L + ROAD_R) / 2 else 1

        if traffic_spawn_cd <= 0:
            traffic_spawn_cd = random.uniform(1.1, 2.0)
            lane_idx = random.randint(0, 2)
            lx = lane_centers[lane_idx]
            if not any(abs(c["x"] - lx) < 60 and c["y"] < 80 for c in traffic):
                model = random.choice(CAR_MODELS)
                traffic.append({
                    "x": lx, "y": -120.0, "model": model, "speed": model["spd"] + random.uniform(-4, 6),
                    "shifting": 0, "near_missed": False
                })

        if pkg_spawn_cd <= 0:
            pkg_spawn_cd = random.uniform(1.3, 2.2)
            is_vip = random.random() < 0.25
            lane_idx = random.randint(0, 2)
            packages.append({
                "x": lane_centers[lane_idx] + random.uniform(-25, 25),
                "y": -60.0,
                "is_vip": is_vip,
                "pts": 25 if is_vip else 10,
                "color": C_GOLD if is_vip else C_GREEN,
                "bob": random.random() * 6.28
            })

        if hazard_spawn_cd <= 0:
            hazard_spawn_cd = random.uniform(3.0, 5.0)
            hazards.append({
                "x": random.randint(int(ROAD_L + 50), int(ROAD_R - 50)),
                "y": -60.0,
                "radius": random.randint(18, 25)
            })

        player_rect = pygame.Rect(int(player_x - bike_w / 2), int(player_y - bike_h / 2), bike_w, bike_h)

        for car in list(traffic):
            if car["shifting"] != 0:
                car["x"] += car["shifting"] * 85.0 * dt
                car["x"] = max(ROAD_L + 35, min(ROAD_R - 35, car["x"]))

            rel_speed_px = (speed_kmh - car["speed"]) * 7.4
            car["y"] += rel_speed_px * dt

            car_rect = pygame.Rect(int(car["x"] - car["model"]["w"] / 2),
                                   int(car["y"] - car["model"]["h"] / 2),
                                   car["model"]["w"], car["model"]["h"])

            if player_rect.colliderect(car_rect):
                shake_timer = 0.32
                speed_kmh = max(min_speed, speed_kmh - 35.0)
                score = max(0, score - 8)
                combo = 0
                floating_texts.append({"text": "TABRAKAN! -8", "x": player_x, "y": player_y - 20, "color": C_RED, "alpha": 1.0})
                for _ in range(16):
                    particles.append({
                        "x": player_x, "y": player_y,
                        "vx": random.uniform(-180, 180), "vy": random.uniform(-180, 180),
                        "color": C_RED, "life": 0.45, "max_life": 0.45
                    })
                traffic.remove(car)
                continue

            if not car["near_missed"] and car["y"] > player_y - 30 and car["y"] < player_y + 30:
                lateral_dist = abs(car["x"] - player_x)
                if 42 < lateral_dist < 72 and speed_kmh > car["speed"] + 12:
                    car["near_missed"] = True
                    combo += 1
                    bonus = 5 + (combo * 2)
                    score += bonus
                    floating_texts.append({"text": f"SALIP TIPIS! +{bonus}", "x": player_x, "y": player_y - 24, "color": C_GOLD, "alpha": 1.0})

            if car["y"] > H + 160 or car["y"] < -260:
                traffic.remove(car)

        for pkg in list(packages):
            pkg["y"] += road_speed_px * dt
            pkg["bob"] += dt * 5.0
            pkg_rect = pygame.Rect(int(pkg["x"] - 20), int(pkg["y"] - 20), 40, 40)

            if player_rect.colliderect(pkg_rect):
                pts = pkg["pts"]
                delivered_count += 1
                combo += 1
                combo_bonus = 3 if combo >= 5 else 0
                total_pts = pts + combo_bonus
                score += total_pts

                label = f"+{total_pts} PAKET!" if not pkg["is_vip"] else f"+{total_pts} VIP EXPRESS!"
                floating_texts.append({"text": label, "x": pkg["x"], "y": player_y - 24, "color": pkg["color"], "alpha": 1.0})

                p_col = C_GOLD if pkg["is_vip"] else C_LIME
                for _ in range(14):
                    particles.append({
                        "x": pkg["x"], "y": pkg["y"],
                        "vx": random.uniform(-150, 150), "vy": random.uniform(-150, 150),
                        "color": p_col, "life": 0.5, "max_life": 0.5
                    })
                packages.remove(pkg)
            elif pkg["y"] > H + 60:
                packages.remove(pkg)

        for hz in list(hazards):
            hz["y"] += road_speed_px * dt
            hz_rect = pygame.Rect(int(hz["x"] - hz["radius"]), int(hz["y"] - hz["radius"]),
                                  hz["radius"] * 2, hz["radius"] * 2)

            if player_rect.colliderect(hz_rect):
                shake_timer = 0.25
                speed_kmh = max(min_speed, speed_kmh - 22.0)
                score = max(0, score - 5)
                combo = 0
                floating_texts.append({"text": "LUBANG! -5", "x": player_x, "y": player_y - 18, "color": C_RED, "alpha": 1.0})
                for _ in range(10):
                    particles.append({
                        "x": hz["x"], "y": hz["y"],
                        "vx": random.uniform(-100, 100), "vy": random.uniform(-100, 100),
                        "color": (90, 70, 50), "life": 0.4, "max_life": 0.4
                    })
                hazards.remove(hz)
            elif hz["y"] > H + 50:
                hazards.remove(hz)

        if random.random() < (0.6 if is_gas else 0.3):
            particles.append({
                "x": player_x + (5 if lean_angle >= 0 else -5),
                "y": player_y + 36,
                "vx": random.uniform(-12, 12) - steer_dir * 18,
                "vy": random.uniform(60, 110),
                "color": (210, 215, 210),
                "life": 0.35, "max_life": 0.35
            })

        if is_brake and speed_kmh > 45:
            for _ in range(2):
                particles.append({
                    "x": player_x + random.uniform(-8, 8),
                    "y": player_y + 34,
                    "vx": random.uniform(-40, 40),
                    "vy": random.uniform(20, 60),
                    "color": (245, 175, 40),
                    "life": 0.25, "max_life": 0.25
                })

        for p in list(particles):
            p["x"] += p["vx"] * dt
            p["y"] += p["vy"] * dt
            p["life"] -= dt
            if p["life"] <= 0:
                particles.remove(p)

        for ft in list(floating_texts):
            ft["y"] -= 55.0 * dt
            ft["alpha"] -= dt * 1.4
            if ft["alpha"] <= 0:
                floating_texts.remove(ft)

        shake_x, shake_y = 0, 0
        if shake_timer > 0:
            shake_x = random.randint(-5, 5)
            shake_y = random.randint(-5, 5)

        screen.fill(C_GRASS)
        pygame.draw.rect(screen, C_SIDEWALK, (shake_x + ROAD_L - 30, shake_y, 30, H))
        pygame.draw.rect(screen, C_SIDEWALK, (shake_x + ROAD_R, shake_y, 30, H))

        pygame.draw.rect(screen, C_ROAD, (shake_x + ROAD_L, shake_y, ROAD_W, H))

        curb_step = 40
        for y_curb in range(-curb_step, H + curb_step, curb_step):
            cy = y_curb + int(road_scroll) % curb_step + shake_y
            col = C_RED if (y_curb // curb_step) % 2 == 0 else C_WHITE
            pygame.draw.rect(screen, col, (shake_x + ROAD_L - 8, cy, 8, curb_step // 2))
            pygame.draw.rect(screen, col, (shake_x + ROAD_R, cy, 8, curb_step // 2))

        dash_len = 42
        dash_gap = 38
        dash_total = dash_len + dash_gap
        for lx in (ROAD_L + LANE_W, ROAD_L + LANE_W * 2):
            for y_dash in range(-dash_total, H + dash_total, dash_total):
                dy = y_dash + int(road_scroll) % dash_total + shake_y
                pygame.draw.rect(screen, C_WHITE, (shake_x + int(lx) - 3, dy, 6, dash_len), border_radius=2)

        pygame.draw.line(screen, C_YELLOW, (shake_x + ROAD_L + 5, 0), (shake_x + ROAD_L + 5, H), 3)
        pygame.draw.line(screen, C_YELLOW, (shake_x + ROAD_R - 5, 0), (shake_x + ROAD_R - 5, H), 3)

        for t in trees:
            tx = shake_x + (ROAD_L - 75 if t["side"] else ROAD_R + 75)
            ty = int(t["y"]) + shake_y
            pygame.draw.circle(screen, (30, 80, 40), (tx + 3, ty + 4), 26)
            pygame.draw.circle(screen, (60, 145, 75), (tx, ty), 24)
            pygame.draw.circle(screen, (85, 175, 95), (tx - 5, ty - 6), 14)

        for hz in hazards:
            hx = int(hz["x"]) + shake_x
            hy = int(hz["y"]) + shake_y
            hr = hz["radius"]
            pygame.draw.ellipse(screen, (20, 22, 20), (hx - hr, hy - hr // 2, hr * 2, hr))
            pygame.draw.ellipse(screen, (45, 55, 50), (hx - hr + 3, hy - hr // 2 + 2, (hr - 3) * 2, hr - 4), 2)

        for pkg in packages:
            px_i = int(pkg["x"]) + shake_x
            py_i = int(pkg["y"] + math.sin(pkg["bob"]) * 4.0) + shake_y

            glow_surf = pygame.Surface((56, 56), pygame.SRCALPHA)
            glow_col = (*pkg["color"], 60)
            pygame.draw.circle(glow_surf, glow_col, (28, 28), 24)
            screen.blit(glow_surf, (px_i - 28, py_i - 28))

            pygame.draw.rect(screen, (190, 135, 75), (px_i - 16, py_i - 16, 32, 32), border_radius=6)
            pygame.draw.rect(screen, pkg["color"], (px_i - 16, py_i - 4, 32, 8))
            pygame.draw.rect(screen, pkg["color"], (px_i - 4, py_i - 16, 8, 32))
            pygame.draw.rect(screen, (255, 255, 255), (px_i - 16, py_i - 16, 32, 32), width=2, border_radius=6)

            txt = "⭐" if pkg["is_vip"] else "📦"
            p_s = font_small.render(txt, True, (255, 255, 255))
            screen.blit(p_s, (px_i - p_s.get_width() // 2, py_i - p_s.get_height() // 2))

        for car in traffic:
            cx = int(car["x"]) + shake_x
            cy = int(car["y"]) + shake_y
            cw = car["model"]["w"]
            ch = car["model"]["h"]

            pygame.draw.rect(screen, (15, 18, 16), (cx - cw // 2 + 4, cy - ch // 2 + 5, cw, ch), border_radius=10)
            pygame.draw.rect(screen, car["model"]["color"], (cx - cw // 2, cy - ch // 2, cw, ch), border_radius=10)

            pygame.draw.rect(screen, (25, 30, 35), (cx - cw // 2 + 5, cy - ch // 2 + 14, cw - 10, ch - 28), border_radius=6)
            pygame.draw.rect(screen, car["model"]["roof"], (cx - cw // 2 + 8, cy - ch // 2 + 22, cw - 16, ch - 44), border_radius=4)

            pygame.draw.rect(screen, (255, 250, 160), (cx - cw // 2 + 4, cy - ch // 2 + 2, 8, 4), border_radius=2)
            pygame.draw.rect(screen, (255, 250, 160), (cx + cw // 2 - 12, cy - ch // 2 + 2, 8, 4), border_radius=2)
            pygame.draw.rect(screen, C_RED, (cx - cw // 2 + 4, cy + ch // 2 - 5, 9, 4), border_radius=2)
            pygame.draw.rect(screen, C_RED, (cx + cw // 2 - 13, cy + ch // 2 - 5, 9, 4), border_radius=2)

        mx = int(player_x) + shake_x
        my = int(player_y) + shake_y

        beam_surf = pygame.Surface((W, H), pygame.SRCALPHA)
        beam_pts = [
            (mx - 8, my - 24),
            (mx + 8, my - 24),
            (mx + int(55 + lean_angle * 1.5), my - 210),
            (mx - int(55 - lean_angle * 1.5), my - 210)
        ]
        pygame.draw.polygon(beam_surf, C_HEADLIGHT, beam_pts)
        screen.blit(beam_surf, (0, 0))

        if horn_timer > 0:
            horn_surf = pygame.Surface((W, H), pygame.SRCALPHA)
            h_rad = int((0.45 - horn_timer) * 260) + 30
            pygame.draw.arc(horn_surf, C_HORN_WAVE, (mx - h_rad, my - 60 - h_rad, h_rad * 2, h_rad * 2),
                            math.pi * 0.25, math.pi * 0.75, 4)
            screen.blit(horn_surf, (0, 0))

        motor_surf = pygame.Surface((90, 110), pygame.SRCALPHA)
        mc_x, mc_y = 45, 55

        pygame.draw.ellipse(motor_surf, (15, 18, 16, 120), (mc_x - 14, mc_y - 30, 28, 70))
        pygame.draw.rect(motor_surf, (20, 20, 20), (mc_x - 5, mc_y - 42, 10, 24), border_radius=4)
        pygame.draw.rect(motor_surf, (20, 20, 20), (mc_x - 5, mc_y + 18, 10, 26), border_radius=4)
        pygame.draw.rect(motor_surf, C_GREEN, (mc_x - 10, mc_y - 24, 20, 48), border_radius=8)
        pygame.draw.rect(motor_surf, C_LIME, (mc_x - 7, mc_y - 18, 14, 20), border_radius=5)
        pygame.draw.line(motor_surf, (35, 40, 38), (mc_x - 22, mc_y - 26), (mc_x + 22, mc_y - 26), 4)
        pygame.draw.circle(motor_surf, (230, 230, 230), (mc_x - 22, mc_y - 28), 3)
        pygame.draw.circle(motor_surf, (230, 230, 230), (mc_x + 22, mc_y - 28), 3)

        pygame.draw.ellipse(motor_surf, (22, 60, 35), (mc_x - 13, mc_y - 14, 26, 26))
        pygame.draw.circle(motor_surf, (245, 245, 245), (mc_x, mc_y - 4), 10)
        pygame.draw.rect(motor_surf, C_LIME, (mc_x - 7, mc_y - 10, 14, 6), border_radius=2)

        pygame.draw.rect(motor_surf, C_DARK, (mc_x - 17, mc_y + 12, 34, 28), border_radius=6)
        pygame.draw.rect(motor_surf, C_GREEN, (mc_x - 15, mc_y + 14, 30, 24), border_radius=4)
        box_txt = font_small.render("SAKINAH", True, (255, 255, 255))
        motor_surf.blit(box_txt, (mc_x - box_txt.get_width() // 2, mc_y + 20))

        tail_col = (255, 40, 40) if is_brake else (180, 25, 25)
        pygame.draw.rect(motor_surf, tail_col, (mc_x - 6, mc_y + 40, 12, 4), border_radius=2)

        rotated_motor = pygame.transform.rotate(motor_surf, -lean_angle)
        rot_rect = rotated_motor.get_rect(center=(mx, my))
        screen.blit(rotated_motor, rot_rect)

        for p in particles:
            p_rad = max(1, int(4 * (p["life"] / p["max_life"])))
            pygame.draw.circle(screen, p["color"], (int(p["x"]) + shake_x, int(p["y"]) + shake_y), p_rad)

        for ft in floating_texts:
            f_surf = font_pop.render(ft["text"], True, ft["color"])
            screen.blit(f_surf, (int(ft["x"]) - f_surf.get_width() // 2 + shake_x, int(ft["y"]) + shake_y))

        hud_bg = pygame.Surface((W, 80), pygame.SRCALPHA)
        hud_bg.fill((16, 28, 20, 235))
        screen.blit(hud_bg, (0, 0))
        pygame.draw.line(screen, C_GREEN, (0, 80), (W, 80), 3)

        title_s = font_title.render("KURIR SAKINAH EXPRESS", True, C_LIME)
        screen.blit(title_s, (20, 14))
        sub_s = font_small.render("Simulasi Antar Pesanan Sakinah Mart", True, (170, 195, 180))
        screen.blit(sub_s, (20, 44))

        spd_box = pygame.Rect(290, 12, 170, 56)
        pygame.draw.rect(screen, (24, 40, 30), spd_box, border_radius=8)
        pygame.draw.rect(screen, C_GREEN, spd_box, width=2, border_radius=8)
        spd_val = font_speed.render(f"{int(speed_kmh)}", True, C_WHITE)
        spd_unit = font_bold.render("KM/H", True, C_LIME)
        screen.blit(spd_val, (spd_box.x + 22, spd_box.y + 10))
        screen.blit(spd_unit, (spd_box.x + spd_val.get_width() + 28, spd_box.y + 18))

        spd_ratio = (speed_kmh - min_speed) / (max_speed - min_speed)
        pygame.draw.rect(screen, (40, 60, 48), (spd_box.x + 8, spd_box.bottom - 8, spd_box.w - 16, 4), border_radius=2)
        pygame.draw.rect(screen, C_LIME if speed_kmh < 90 else C_RED,
                         (spd_box.x + 8, spd_box.bottom - 8, int((spd_box.w - 16) * spd_ratio), 4), border_radius=2)

        score_box = pygame.Rect(475, 12, 175, 56)
        pygame.draw.rect(screen, (24, 40, 30), score_box, border_radius=8)
        pygame.draw.rect(screen, C_GOLD, score_box, width=2, border_radius=8)
        score_t = font_bold.render(f"SKOR: {score}", True, C_GOLD)
        pkg_t = font_reg.render(f"📦 Terantar: {delivered_count}", True, C_WHITE)
        screen.blit(score_t, (score_box.x + 16, score_box.y + 8))
        screen.blit(pkg_t, (score_box.x + 16, score_box.y + 30))

        time_box = pygame.Rect(665, 12, 155, 56)
        pygame.draw.rect(screen, (24, 40, 30), time_box, border_radius=8)
        time_col = C_RED if time_left < 10 else C_WHITE
        pygame.draw.rect(screen, time_col, time_box, width=2, border_radius=8)
        time_t = font_bold.render(f"WAKTU: {int(ceil_int(time_left))}s", True, time_col)
        screen.blit(time_t, (time_box.centerx - time_t.get_width() // 2, time_box.y + 10))
        t_prog = time_left / duration
        pygame.draw.rect(screen, (40, 60, 48), (time_box.x + 10, time_box.bottom - 12, time_box.w - 20, 6), border_radius=3)
        pygame.draw.rect(screen, time_col, (time_box.x + 10, time_box.bottom - 12, int((time_box.w - 20) * t_prog), 6), border_radius=3)

        if combo >= 3:
            combo_surf = font_bold.render(f"🔥 COMBO x{combo}!", True, C_GOLD)
            pygame.draw.rect(screen, (20, 32, 24), (20, 95, combo_surf.get_width() + 20, 32), border_radius=6)
            pygame.draw.rect(screen, C_GOLD, (20, 95, combo_surf.get_width() + 20, 32), width=2, border_radius=6)
            screen.blit(combo_surf, (30, 101))

        footer_s = pygame.Surface((W, 36), pygame.SRCALPHA)
        footer_s.fill((16, 24, 18, 220))
        screen.blit(footer_s, (0, H - 36))
        guide_t = font_small.render("[W / ↑] Gas  •  [S / ↓] Rem  •  [A / D / ← / →] Setir  •  [Spasi] Klakson  •  [Esc] Keluar", True, (215, 230, 220))
        screen.blit(guide_t, ((W - guide_t.get_width()) // 2, H - 26))

        pygame.display.flip()

    try:
        pygame.quit()
    except Exception:
        pass

    if aborted:
        _sb_abort_game(None, storefront, session)
    else:
        _sb_finalize_game(storefront, account, session, score)


def _sb_open_game_motor_tkinter(storefront, account, session):
    """Simulasi Menyetir Motor Kurir Sakinah 2D berbasis Tkinter Canvas."""
    C = storefront._storefront_colors
    win = tk.Toplevel(storefront.app.root)
    win.title("Kurir Sakinah Express — Simulasi Menyetir Motor 2D")
    win.configure(bg=C["bg"])
    W, H = px(780), px(580)
    win.geometry(f"{W}x{H}")
    win.minsize(px(650), px(500))
    win.transient(storefront.app.root)
    win.protocol("WM_DELETE_WINDOW", lambda: _sb_abort_game(win, storefront, session))

    head = tk.Frame(win, bg="#15241B", padx=px(18), pady=px(10))
    head.pack(fill="x")
    tk.Label(head, text="KURIR SAKINAH EXPRESS", font=F(15, "bold"), fg="#A6C81E", bg="#15241B").pack(side="left")

    spd_var = tk.StringVar(value="55 KM/H")
    dist_var = tk.StringVar(value="Jarak: 0 m")
    time_var = tk.StringVar(value="Waktu: 45 dtk")

    tk.Label(head, textvariable=dist_var, font=F(12, "bold"), fg="#E08A00", bg="#15241B").pack(side="right", padx=(px(16), 0))
    tk.Label(head, textvariable=spd_var, font=F(12, "bold"), fg="#FFFFFF", bg="#15241B").pack(side="right", padx=(px(16), 0))
    tk.Label(head, textvariable=time_var, font=F(12, "bold"), fg="#2E9E5B", bg="#15241B").pack(side="right")

    canvas = tk.Canvas(win, bg="#2E753A", highlightthickness=0, bd=0)
    canvas.pack(fill="both", expand=True)

    tk.Label(win, text="[W / ↑] Gas  •  [S / ↓] Rem  •  [A / D / ← / →] Setir  •  [Spasi] Klakson  •  Capai 500m untuk menang!",
             font=F(9), fg=C["muted"], bg=C["bg"]).pack(pady=(px(4), px(8)))

    state = {
        "running": True, "time_left": 45.0, "speed": 55.0,
        "player_x": 0.5, "distance": 0.0, "scroll": 0.0,
        "keys": set(), "traffic": [], "horn_timer": 0.0,
        "next_traffic": 1.0, "shake": 0, "after_id": None
    }

    def on_key_down(e):
        sym = e.keysym.lower()
        state["keys"].add(sym)
        if sym == "space":
            state["horn_timer"] = 0.5
        elif sym == "escape":
            finish(aborted=True)

    def on_key_up(e):
        sym = e.keysym.lower()
        state["keys"].discard(sym)

    win.bind("<KeyPress>", on_key_down)
    win.bind("<KeyRelease>", on_key_up)

    def finish(aborted=False):
        if not state["running"]:
            return
        state["running"] = False
        if state["after_id"]:
            try: win.after_cancel(state["after_id"])
            except Exception: pass
        if aborted:
            _sb_abort_game(win, storefront, session)
        else:
            final_score = int(state["distance"] / 10.0)
            _sb_finalize_game(storefront, account, session, final_score, win=win)

    def tick():
        if not state["running"] or not win.winfo_exists():
            return
        cw, ch = max(canvas.winfo_width(), 300), max(canvas.winfo_height(), 200)
        dt = 0.05

        state["time_left"] = max(0.0, state["time_left"] - dt)
        if state["time_left"] <= 0:
            finish(aborted=False)
            return

        is_gas = "w" in state["keys"] or "up" in state["keys"]
        is_brake = "s" in state["keys"] or "down" in state["keys"]
        is_left = "a" in state["keys"] or "left" in state["keys"]
        is_right = "d" in state["keys"] or "right" in state["keys"]

        if is_gas:
            state["speed"] = min(105.0, state["speed"] + 40.0 * dt)
        elif is_brake:
            state["speed"] = max(26.0, state["speed"] - 65.0 * dt)
        else:
            if state["speed"] > 55.0: state["speed"] = max(55.0, state["speed"] - 14.0 * dt)
            elif state["speed"] < 55.0: state["speed"] = min(55.0, state["speed"] + 18.0 * dt)

        steer = 0
        if is_left: steer -= 1
        if is_right: steer += 1
        state["player_x"] = max(0.28, min(0.72, state["player_x"] + steer * 0.038))

        m_per_s = state["speed"] * (1000.0 / 3600.0)
        state["distance"] += m_per_s * dt
        scroll_speed = state["speed"] * 6.5 * dt
        state["scroll"] = (state["scroll"] + scroll_speed) % 80.0

        if state["horn_timer"] > 0:
            state["horn_timer"] -= dt
            for c in state["traffic"]:
                if abs(c["x"] - state["player_x"]) < 0.12 and 0 < (ch * 0.78 - c["y"]) < 200:
                    c["x"] += (0.12 if c["x"] < 0.5 else -0.12)

        state["next_traffic"] -= dt
        if state["next_traffic"] <= 0:
            state["next_traffic"] = random.uniform(1.2, 2.2)
            lane_x = random.choice([0.34, 0.50, 0.66])
            car_col = random.choice(["#2570C3", "#C52D2D", "#E6AF19", "#FFFFFF"])
            state["traffic"].append({"x": lane_x, "y": -60.0, "color": car_col, "spd": random.uniform(36, 48)})

        px_pos = state["player_x"] * cw
        py_pos = ch * 0.80
        player_box = (px_pos - 18, py_pos - 32, px_pos + 18, py_pos + 32)

        for c in list(state["traffic"]):
            rel_speed = (state["speed"] - c["spd"]) * 6.5 * dt
            c["y"] += rel_speed
            cx_pos = c["x"] * cw
            c_box = (cx_pos - 20, c["y"] - 35, cx_pos + 20, c["y"] + 35)

            if not (player_box[2] < c_box[0] or player_box[0] > c_box[2] or
                    player_box[3] < c_box[1] or player_box[1] > c_box[3]):
                state["speed"] = max(26.0, state["speed"] - 30.0)
                state["distance"] = max(0.0, state["distance"] - 25.0)
                state["shake"] = 4
                state["traffic"].remove(c)
                continue

            if c["y"] > ch + 100 or c["y"] < -150:
                state["traffic"].remove(c)

        canvas.delete("all")
        shake_off = random.randint(-4, 4) if state["shake"] > 0 else 0
        if state["shake"] > 0: state["shake"] -= 1

        rl, rr = cw * 0.22 + shake_off, cw * 0.78 + shake_off
        canvas.create_rectangle(rl, 0, rr, ch, fill="#232624", outline="")

        step = 40
        for y in range(-step, int(ch) + step, step):
            cy_pos = y + (state["scroll"] % step)
            col = "#D72F2F" if (y // step) % 2 == 0 else "#FFFFFF"
            canvas.create_rectangle(rl - 10, cy_pos, rl, cy_pos + step // 2, fill=col, outline="")
            canvas.create_rectangle(rr, cy_pos, rr + 10, cy_pos + step // 2, fill=col, outline="")

        lane_w = (rr - rl) / 3.0
        for lx in [rl + lane_w, rl + lane_w * 2]:
            for y in range(-80, int(ch) + 80, 80):
                my_pos = y + (state["scroll"] % 80)
                canvas.create_rectangle(lx - 2, my_pos, lx + 2, my_pos + 42, fill="#FFFFFF", outline="")

        for c in state["traffic"]:
            cx_pos = c["x"] * cw + shake_off
            cy_pos = c["y"]
            canvas.create_rectangle(cx_pos - 18, cy_pos - 32, cx_pos + 18, cy_pos + 32, fill=c["color"], outline="#111111", width=2)
            canvas.create_rectangle(cx_pos - 14, cy_pos - 15, cx_pos + 14, cy_pos + 15, fill="#222B32", outline="")
            canvas.create_rectangle(cx_pos - 16, cy_pos + 28, cx_pos - 8, cy_pos + 32, fill="#E02020", outline="")
            canvas.create_rectangle(cx_pos + 8, cy_pos + 28, cx_pos + 16, cy_pos + 32, fill="#E02020", outline="")

        canvas.create_polygon(px_pos - 6, py_pos - 20, px_pos + 6, py_pos - 20,
                              px_pos + 40, py_pos - 130, px_pos - 40, py_pos - 130,
                              fill="#FFF8DC", outline="", stipple="gray50")

        canvas.create_rectangle(px_pos - 5, py_pos - 38, px_pos + 5, py_pos - 20, fill="#111111", outline="")
        canvas.create_rectangle(px_pos - 5, py_pos + 18, px_pos + 5, py_pos + 36, fill="#111111", outline="")
        canvas.create_rectangle(px_pos - 10, py_pos - 22, px_pos + 10, py_pos + 20, fill="#0B9A4A", outline="#A6C81E", width=2)
        canvas.create_line(px_pos - 18, py_pos - 20, px_pos + 18, py_pos - 20, fill="#222222", width=3)
        canvas.create_oval(px_pos - 9, py_pos - 10, px_pos + 9, py_pos + 8, fill="#FFFFFF", outline="#111111")
        canvas.create_rectangle(px_pos - 15, py_pos + 12, px_pos + 15, py_pos + 32, fill="#066332", outline="#FFFFFF")
        canvas.create_text(px_pos, py_pos + 22, text="SAKINAH", font=("Arial", 7, "bold"), fill="#FFFFFF")

        spd_var.set(f"{int(state['speed'])} KM/H")
        dist_var.set(f"Jarak: {int(state['distance'])} m")
        time_var.set(f"Waktu: {int(state['time_left'])} dtk")

        state["after_id"] = win.after(50, tick)

    canvas.bind("<Configure>", lambda _e: canvas.focus_set())
    canvas.focus_set()
    win.after(100, tick)


def _sb_open_game(storefront):
    account = storefront._current_customer()
    if not account:
        messagebox.showinfo("Masuk diperlukan", "Masuk atau daftar sebelum bermain agar hadiah tersimpan ke akun.", parent=storefront)
        storefront.open_customer_account(); return
    points = int(account.get("points", 100) or 0)
    if points < 10:
        messagebox.showwarning("Poin tidak cukup", "Kurir Sakinah Express membutuhkan 10 poin untuk satu ronde.", parent=storefront); return
    sessions = storefront.store.__dict__.setdefault("snack_catcher_sessions", [])
    today = today_iso()
    played_today = sum(1 for s in sessions if s.get("username", "").casefold() == account.get("username", "").casefold() and s.get("date") == today)
    if played_today >= 3:
        messagebox.showinfo("Batas harian tercapai", "Kamu sudah memainkan 3 ronde hari ini. Coba lagi besok!", parent=storefront); return
    session_id = _snack_uuid.uuid4().hex
    session = {"session_id": session_id, "username": account["username"], "date": today, "entry_fee": 10, "score": 0, "voucher_id": None, "status": "playing", "started_at": now_str()}
    old_points = points
    account["points"] = points - 10
    sessions.append(session)
    if not storefront.store.save():
        account["points"] = old_points; sessions.remove(session)
        messagebox.showerror("Gagal menyimpan", "Biaya bermain tidak dapat disimpan. Permainan belum dimulai.", parent=storefront); return
    storefront._refresh_profile_button()

    if PYGAME_OK:
        try:
            _sb_open_game_pygame(storefront, account, session)
            return
        except Exception as e:
            print(f"[Game] Pygame error: {e}", file=sys.stderr)

    _sb_open_game_motor_tkinter(storefront, account, session)


def _sb_checkout_with_vouchers(self, parent):
    if not self.cart:
        messagebox.showinfo("Keranjang kosong", "Tambahkan produk sebelum checkout.", parent=parent); return
    win = tk.Toplevel(self.app.root)
    win.title("Checkout Pesanan — Sakinah Mart")
    win.configure(bg=T.BG); win.geometry(f"{px(560)}x{px(690)}"); win.minsize(px(500), px(600)); win.transient(parent)
    outer = tk.Frame(win, bg=T.BG, padx=px(18), pady=px(14)); outer.pack(fill="both", expand=True)
    box = tk.Frame(outer, bg=T.CARD, padx=px(20), pady=px(18)); box.pack(fill="both", expand=True)
    tk.Label(box, text="Data Pemesan & Voucher", font=F(17, "bold"), fg=T.TEXT, bg=T.CARD).pack(anchor="w", pady=(0, px(10)))
    name = tk.StringVar(); phone = tk.StringVar(); address = tk.StringVar(); notes = tk.StringVar()
    fields = [("Nama pemesan *", name), ("Nomor kontak", phone), ("Alamat / lokasi pengambilan *", address), ("Catatan (opsional)", notes)]
    for label, var in fields:
        tk.Label(box, text=label, font=F(9, "bold"), fg=T.TEXT, bg=T.CARD).pack(anchor="w", pady=(px(5), px(2)))
        styled_entry(box, var, width=42, font=F(10)).pack(fill="x", ipady=px(3))
    account = self._current_customer()
    active_vouchers = []
    if account:
        active_vouchers = [v for v in _sb_customer_vouchers(self, account) if v.get("status") == "available" and str(v.get("expires_at", "9999-12-31"))[:10] >= today_iso()]
    usable = min(15, len(active_vouchers))
    voucher_var = tk.StringVar(value="0")
    vframe = tk.Frame(box, bg=T.CARD); vframe.pack(fill="x", pady=(px(10), px(4)))
    tk.Label(vframe, text="Voucher diskon (maks. 15%)", font=F(9, "bold"), fg=T.TEXT, bg=T.CARD).pack(anchor="w")
    options = ["0"] + [str(i) for i in range(1, usable+1)]
    if usable:
        tk.Label(vframe, text=f"Tersedia {len(active_vouchers)} voucher 1%. Pilih jumlah voucher yang ingin dipakai.", font=F(8), fg=T.MUTED, bg=T.CARD).pack(anchor="w", pady=(px(3), px(4)))
    else:
        tk.Label(vframe, text="Tidak ada voucher aktif pada akun ini. Kamu tetap bisa menyelesaikan pesanan.", font=F(8), fg=T.MUTED, bg=T.CARD).pack(anchor="w", pady=(px(3), px(4)))
    combo = ttk.Combobox(vframe, textvariable=voucher_var, values=options, state="readonly", width=8, font=F(9)); combo.pack(anchor="w")
    total_var = tk.StringVar(value="")
    def calc_total():
        subtotal = 0
        for code, qty in self.cart.items():
            p = self.store.products.get(code)
            if p: subtotal += int(p.get("harga", 0))*qty
        try: count = min(15, max(0, int(voucher_var.get())))
        except ValueError: count = 0
        discount = (subtotal * count) // 100
        total_var.set(f"Subtotal: {rupiah(subtotal)}\nDiskon: {count}%  (−{rupiah(discount)})\nTotal bayar: {rupiah(subtotal-discount)}")
    combo.bind("<<ComboboxSelected>>", lambda _e: calc_total())
    tk.Label(box, textvariable=total_var, font=F(10, "bold"), fg=T.PRIMARY, bg=T.CARD, justify="left").pack(anchor="w", pady=(px(8), px(4)))
    calc_total()
    tk.Label(box, text="Pesanan dicatat di aplikasi. Pembayaran tidak diproses secara langsung.", font=F(8), fg=T.MUTED, bg=T.CARD, wraplength=px(440), justify="left").pack(anchor="w", pady=(px(5), px(8)))
    def submit():
        nm, addr = name.get().strip(), address.get().strip()
        if not nm or not addr:
            messagebox.showwarning("Data belum lengkap", "Nama dan alamat/lokasi pengambilan wajib diisi.", parent=win); return
        lines = []; subtotal = 0
        for code, qty in self.cart.items():
            p = self.store.products.get(code)
            if not p or not p.get("aktif", True) or self.store.stock_of(code) < qty:
                messagebox.showwarning("Stok berubah", f"Stok {p.get('nama', code) if p else code} tidak lagi mencukupi. Periksa keranjang.", parent=win)
                win.destroy(); self.app.show_customer_home(); return
            line_total = int(p.get("harga", 0))*qty
            lines.append({"kode": code, "nama": p["nama"], "jumlah": qty, "harga": int(p.get("harga", 0)), "subtotal": line_total})
            subtotal += line_total
        try: count = min(15, max(0, int(voucher_var.get())))
        except ValueError: count = 0
        # Validasi ulang voucher pada saat submit, bukan hanya saat form dibuka.
        current_vouchers = _sb_customer_vouchers(self, account) if account else []
        available_now = [v for v in current_vouchers if v.get("status") == "available" and str(v.get("expires_at", "9999-12-31"))[:10] >= today_iso()]
        if count > 15 or count > len(available_now):
            messagebox.showwarning("Voucher berubah", "Jumlah voucher aktif berubah. Silakan periksa pilihan voucher.", parent=win); return
        count = min(count, 15)
        discount = (subtotal * count) // 100
        total = max(0, subtotal-discount)
        used_vouchers = available_now[:count]
        oid = "CUS-" + dt.datetime.now().strftime("%Y%m%d-%H%M%S-") + str(random.randint(100, 999))
        order = {"id": oid, "waktu": now_str(), "tanggal": today_iso(), "nama": nm, "kontak": phone.get().strip(),
                 "alamat": addr, "catatan": notes.get().strip(), "items": lines, "subtotal": subtotal,
                 "discount_percent": count, "discount_amount": discount, "voucher_ids": [v.get("voucher_id") for v in used_vouchers],
                 "total": total, "status": "Menunggu konfirmasi", "sumber": "Etalase pelanggan"}
        if not hasattr(self.store, "customer_orders"): self.store.customer_orders = []
        old_orders_len = len(self.store.customer_orders)
        previous_statuses = [v.get("status") for v in used_vouchers]
        self.store.customer_orders.append(order)
        for v in used_vouchers: v["status"] = "used"; v["used_at"] = now_str(); v["order_id"] = oid
        self.store.log_event("Pelanggan", "Pesanan pelanggan dibuat", f"{oid}, subtotal {subtotal}, diskon {count}%, total {total}")
        if not self.store.save():
            del self.store.customer_orders[old_orders_len:]
            for v, status in zip(used_vouchers, previous_statuses):
                v["status"] = status; v.pop("used_at", None); v.pop("order_id", None)
            messagebox.showerror("Gagal menyimpan", "Pesanan dan penggunaan voucher belum tersimpan. Silakan coba lagi.", parent=win); return
        self.cart.clear(); win.destroy(); parent.destroy()
        messagebox.showinfo("Pesanan tercatat", f"Pesanan berhasil dicatat.\nNomor pesanan: {oid}\nSubtotal: {rupiah(subtotal)}\nDiskon: {count}% (−{rupiah(discount)})\nTotal: {rupiah(total)}\n\nStaf akan mengonfirmasi pesananmu. Pantau statusnya di menu Pesanan Saya.", parent=self.app.root)
        self.app.show_customer_home()
    actions = tk.Frame(box, bg=T.CARD); actions.pack(fill="x", pady=(px(8), 0))
    flat_button(actions, "Batal", win.destroy, bg=T.CHIP, fg=T.TEXT, font=F(9), padx=px(12), pady=px(8)).pack(side="right", padx=(px(6), 0))
    flat_button(actions, "Konfirmasi Pesanan", submit, bg=T.PRIMARY, fg="white", font=F(9, "bold"), padx=px(13), pady=px(8)).pack(side="right")

CustomerStorefront._sb_customer_vouchers = _sb_customer_vouchers
_customer_show_placeholder_original = CustomerStorefront.show_placeholder
def _sb_show_placeholder(self, kind):
    if kind == "points": return _sb_points_page(self)
    return _customer_show_placeholder_original(self, kind)
CustomerStorefront.show_placeholder = _sb_show_placeholder
CustomerStorefront.checkout = _sb_checkout_with_vouchers

# ==============================================================================
#  SAKINAH MART — PEMBACA EXCEL, VALIDASI DATA, DAN TES MIGRASI
#  Tidak mengubah fitur lama; menambah pemeriksaan agar migrasi dapat diaudit.
# ==============================================================================
BULAN_EN = {"jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "mei": 5, "jun": 6, "jul": 7, "aug": 8,
            "agu": 8, "sep": 9, "oct": 10, "okt": 10, "nov": 11, "dec": 12, "des": 12}


def _sk_date(value):
    """Ubah '05-Nov-2026' (atau tanggal Excel asli) menjadi TTTT-BB-HH."""
    if hasattr(value, "strftime"):
        return value.strftime("%Y-%m-%d")
    parts = str(value).strip().split("-")
    if len(parts) == 3 and parts[1][:3].lower() in BULAN_EN:
        return "%04d-%02d-%02d" % (int(parts[2]), BULAN_EN[parts[1][:3].lower()], int(parts[0]))
    raise ValueError("Format tanggal tidak dikenali: %r" % (value,))


def read_sakinah_excel(path):
    """Baca worksheet 'Inventaris' Sakinah Mart apa adanya (butuh paket openpyxl).

    Satu produk = 2 baris (Masuk lalu Keluar). Kolom No, Jenis, Kode, Nama, Kategori, Satuan, Stok Awal,
    Stok Minimum, Harga hanya terisi pada baris pertama (sel digabung), sehingga baris kedua dihubungkan
    ke produk di atasnya. Mengembalikan (produk, transaksi, rata_rata)."""
    import openpyxl
    ws = openpyxl.load_workbook(path, data_only=True).active
    products, trx, cur, kelompok = [], [], None, ""
    for r in range(2, ws.max_row + 1):
        g = lambda c: ws["%s%s" % (c, r)].value
        if g("C"):
            if g("B"):
                kelompok = str(g("B")).strip()
            cur = {"nomor": int(g("A")), "kelompok": kelompok, "kode": str(g("C")).strip(),
                   "nama": str(g("D")).strip(), "subkategori": str(g("E")).strip(),
                   "satuan": str(g("F")).strip(), "stok_awal": int(g("G")), "stok_min": int(g("H")),
                   "harga": int(g("I"))}
            products.append(cur)
        if cur is None or not g("K"):
            continue
        trx.append({"baris": r, "kode": cur["kode"], "tanggal": _sk_date(g("J")),
                    "jenis": str(g("K")).strip(), "jumlah": int(g("L")),
                    "keterangan": str(g("M") or "").strip()})
    rata = []
    for r in range(2, ws.max_row + 1):
        if ws["P%s" % r].value and str(ws["P%s" % r].value).strip() != "Jenis":
            rata.append({"jenis": str(ws["P%s" % r].value), "stok_masuk": str(ws["Q%s" % r].value or ""),
                         "stok_keluar": str(ws["R%s" % r].value or "")})
    return products, trx, rata


def _sk_reference_embedded():
    prods = [{"nomor": n, "kelompok": k, "kode": c, "nama": nm, "subkategori": sub, "satuan": sat,
              "stok_awal": aw, "stok_min": mn, "harga": hg, "s_akhir": sa}
             for (n, k, c, nm, sub, sat, aw, mn, hg, kv, ct, sa) in SAKINAH_PRODUCTS]
    trx = [{"baris": b, "kode": k, "tanggal": t, "jenis": j, "jumlah": q, "keterangan": ket}
           for (b, k, t, j, q, ket) in SAKINAH_TRANSACTIONS]
    return prods, trx


def _sk_reference_excel(path):
    P, T, R = read_sakinah_excel(path)
    first = {}
    for t in T:
        first.setdefault(t["kode"], t)
    for p in P:
        m = re.search(r"S\.Akhir=(\d+)", first[p["kode"]]["keterangan"])
        p["s_akhir"] = int(m.group(1)) if m else None
    return P, T, R


def validate_sakinah_dataset(store, excel_path=None):
    """Bandingkan database aplikasi dengan data resmi Sakinah Mart. Tidak mengubah data apa pun.
    Sumber pembanding: Excel (bila openpyxl + berkas tersedia) dan data tertanam."""
    problems, notes, lines = [], [], []
    ref_p, ref_t = _sk_reference_embedded()
    sumber = "data tertanam pada kode (hasil baca Excel)"
    excel_p = None
    if excel_path is None:
        cand = os.path.join(BASE_DIR, SAKINAH_EXCEL_NAME)
        excel_path = cand if os.path.exists(cand) else None
    if excel_path:
        try:
            excel_p, excel_t, _r = _sk_reference_excel(excel_path)
            if excel_p != ref_p or [(t["baris"], t["kode"], t["tanggal"], t["jenis"], t["jumlah"], t["keterangan"])
                                    for t in excel_t] != [(t["baris"], t["kode"], t["tanggal"], t["jenis"],
                                                           t["jumlah"], t["keterangan"]) for t in ref_t]:
                problems.append("Data tertanam BERBEDA dari berkas Excel %s." % os.path.basename(excel_path))
            ref_p, ref_t = excel_p, excel_t
            sumber = "berkas Excel %s (dibaca langsung)" % os.path.basename(excel_path)
        except Exception as exc:  # openpyxl tidak ada / berkas tidak terbaca
            notes.append("Berkas Excel tidak dapat dibaca (%s); pembanding memakai data tertanam." % exc)

    prods = store.products
    ref_codes = [p["kode"] for p in ref_p]
    missing = [c for c in ref_codes if c not in prods]
    extra = [c for c in prods if c not in ref_codes]
    for c in missing:
        problems.append("Barang %s tidak ada di database." % c)
    if extra:
        notes.append("Barang tambahan di luar Excel (ditambah pengguna): %s" % ", ".join(extra))

    bad = {"nama": 0, "kategori": 0, "subkategori": 0, "satuan": 0, "stok_awal": 0, "stok_min": 0,
           "harga": 0, "nomor": 0}
    for rp_ in ref_p:
        p = prods.get(rp_["kode"])
        if not p:
            continue
        checks = (("nama", p.get("nama"), rp_["nama"]), ("kategori", p.get("kategori"), rp_["kelompok"]),
                  ("subkategori", p.get("subkategori"), rp_["subkategori"]), ("satuan", p.get("satuan"), rp_["satuan"]),
                  ("stok_awal", p.get("stok_awal"), rp_["stok_awal"]), ("stok_min", p.get("stok_min"), rp_["stok_min"]),
                  ("harga", p.get("harga"), rp_["harga"]), ("nomor", p.get("nomor"), rp_["nomor"]))
        for key, got, want in checks:
            if got != want:
                bad[key] += 1
                problems.append("%s: %s = %r (Excel: %r)" % (rp_["kode"], key, got, want))

    by_row = defaultdict(list)
    for t in store.transactions:
        if t.get("sumber_data") == "Excel Sakinah Mart" and t.get("status") == "Aktif":
            by_row[t.get("excel_baris")].append(t)
    miss_t, bad_t = 0, {"kode": 0, "tanggal": 0, "jenis": 0, "jumlah": 0, "keterangan": 0}
    for rt in ref_t:
        found = by_row.get(rt["baris"], [])
        if len(found) != 1:
            miss_t += 1
            problems.append("Transaksi baris Excel %d (%s %s %s): ditemukan %d catatan (seharusnya 1)." % (
                rt["baris"], rt["kode"], rt["jenis"], rt["tanggal"], len(found)))
            continue
        t = found[0]
        for key, got, want in (("kode", t["kode"], rt["kode"]), ("tanggal", t["tanggal"], rt["tanggal"]),
                               ("jenis", t["jenis"], rt["jenis"]), ("jumlah", t["jumlah"], rt["jumlah"]),
                               ("keterangan", t.get("keterangan_asli"), rt["keterangan"])):
            if got != want:
                bad_t[key] += 1
                problems.append("Baris Excel %d: %s = %r (Excel: %r)" % (rt["baris"], key, got, want))
    extra_t = [t for t in store.transactions if t.get("sumber_data") != "Excel Sakinah Mart" and t["status"] == "Aktif"]
    if extra_t:
        notes.append("Transaksi tambahan di luar Excel: %d (dicatat pengguna setelah migrasi)." % len(extra_t))
    n_masuk = sum(1 for t in store.transactions if t.get("sumber_data") == "Excel Sakinah Mart"
                  and t["jenis"] == "Masuk" and t["status"] == "Aktif")
    n_keluar = sum(1 for t in store.transactions if t.get("sumber_data") == "Excel Sakinah Mart"
                   and t["jenis"] == "Keluar" and t["status"] == "Aktif")

    # perhitungan stok akhir: Stok Awal + Masuk - Keluar, dibandingkan dengan keterangan Excel dan aplikasi
    tabel, selisih_excel, selisih_app = [], [], []
    extra_codes = {t["kode"] for t in extra_t}
    for rp_ in ref_p:
        m = sum(t["jumlah"] for t in ref_t if t["kode"] == rp_["kode"] and t["jenis"] == "Masuk")
        k = sum(t["jumlah"] for t in ref_t if t["kode"] == rp_["kode"] and t["jenis"] == "Keluar")
        hitung = rp_["stok_awal"] + m - k
        app_stock = store.stock_of(rp_["kode"]) if rp_["kode"] in prods else None
        if rp_["s_akhir"] is not None and rp_["s_akhir"] != hitung:
            selisih_excel.append((rp_["kode"], rp_["nama"], hitung, rp_["s_akhir"]))
        if rp_["kode"] not in extra_codes and app_stock is not None and app_stock != hitung:
            selisih_app.append((rp_["kode"], hitung, app_stock))
            problems.append("%s: stok aplikasi %s berbeda dari hitungan Excel %s." % (rp_["kode"], app_stock, hitung))
        tabel.append((rp_["kode"], rp_["nama"], rp_["stok_awal"], m, k, hitung, rp_["s_akhir"], app_stock))

    # sisa data Snack Berkah
    penanda = ("snack berkah", "camilan", "keripik", "basreng", "makaroni", "umkm")
    sisa = []
    for p in prods.values():
        teks = " ".join(str(p.get(x, "")) for x in ("nama", "supplier", "catatan", "kategori")).lower()
        if any(w in teks for w in penanda) or re.match(r"^(PJ|BB|KM)\d", p["kode"]):
            sisa.append("barang %s %s" % (p["kode"], p["nama"]))
    for s in store.suppliers:
        if any(w in (s.get("nama", "") + s.get("alamat", "")).lower() for w in penanda):
            sisa.append("pemasok %s" % s.get("nama"))
    if any(w in str(store.settings.get("nama_usaha", "")).lower() for w in penanda):
        sisa.append("nama usaha: %s" % store.settings.get("nama_usaha"))
    if "snack berkah" in (APP_NAME + APP_SHORT).lower():
        sisa.append("identitas aplikasi")
    for x in sisa:
        problems.append("Sisa data lama: " + x)

    # konsistensi modul (dashboard & analitik membaca database yang sama)
    aktif = [p for p in prods.values() if p.get("aktif", True)]
    counts = store.status_counts()
    modul_ok = (sum(counts.values()) == len(aktif) and
                store.inventory_value() == sum(store.stock_of(p["kode"]) * p["harga"] for p in aktif))
    if not modul_ok:
        problems.append("Ringkasan dashboard tidak konsisten dengan database.")
    try:
        store.reorder_table(); store.abc_analysis(); store.forecast_table(); store.slow_moving()
        store.turnover_table(); analitik_ok = True
    except Exception as exc:
        analitik_ok = False
        problems.append("Modul analitik gagal dihitung: %s" % exc)

    ok = not problems
    mark = lambda cond: "[OK]   " if cond else "[GAGAL]"
    n = len(ref_p)
    lines += ["=" * 78, "LAPORAN VALIDASI DATA SAKINAH MART", "=" * 78,
              "Waktu pemeriksaan : %s" % now_str(), "Database          : %s" % os.path.basename(store.path),
              "Pembanding        : %s" % sumber, "ID dataset        : %s" % store.settings.get("dataset_id"), "",
              "RINGKASAN", "-" * 78,
              "Barang pada Excel / di database      : %d / %d (ditemukan %d)" % (n, len(prods), n - len(missing)),
              "Transaksi pada Excel                 : %d (Masuk %d, Keluar %d)" % (
                  len(ref_t), sum(1 for t in ref_t if t["jenis"] == "Masuk"), sum(1 for t in ref_t if t["jenis"] == "Keluar")),
              "Transaksi Excel tercatat di database : %d (Masuk %d, Keluar %d)" % (n_masuk + n_keluar, n_masuk, n_keluar),
              "Transaksi hilang / ganda             : %d" % miss_t,
              "Ketidaksesuaian atribut barang       : %d" % sum(bad.values()),
              "Ketidaksesuaian atribut transaksi    : %d" % sum(bad_t.values()),
              "Selisih stok akhir hitungan vs keterangan Excel: %d" % len(selisih_excel), "",
              "CHECKLIST AUDIT (15 butir)", "-" * 78,
              "%s 1. Seluruh 50 produk sudah dimasukkan" % mark(n == 50 and not missing),
              "%s 2. Seluruh kode barang sesuai" % mark(not missing),
              "%s 3. Seluruh nama produk sesuai" % mark(bad["nama"] == 0),
              "%s 4. Seluruh kategori (kelompok & turunan) sesuai" % mark(bad["kategori"] == 0 and bad["subkategori"] == 0),
              "%s 5. Seluruh satuan sesuai" % mark(bad["satuan"] == 0),
              "%s 6. Seluruh stok awal sesuai" % mark(bad["stok_awal"] == 0),
              "%s 7. Seluruh stok minimum sesuai" % mark(bad["stok_min"] == 0),
              "%s 8. Seluruh harga sesuai" % mark(bad["harga"] == 0),
              "%s 9. Seluruh transaksi masuk dimasukkan (%d)" % (mark(n_masuk == sum(1 for t in ref_t if t["jenis"] == "Masuk")), n_masuk),
              "%s 10. Seluruh transaksi keluar dimasukkan (%d)" % (mark(n_keluar == sum(1 for t in ref_t if t["jenis"] == "Keluar")), n_keluar),
              "%s 11. Seluruh tanggal transaksi sesuai" % mark(bad_t["tanggal"] == 0 and miss_t == 0),
              "%s 12. Seluruh keterangan dipertahankan" % mark(bad_t["keterangan"] == 0 and miss_t == 0),
              "%s 13. Perhitungan stok akhir benar (aplikasi = awal + masuk - keluar)" % mark(not selisih_app),
              "%s 14. Dashboard & modul analitik memakai data Sakinah Mart" % mark(modul_ok and analitik_ok),
              "%s 15. Tidak ada data contoh Snack Berkah yang tersisa" % mark(not sisa), "",
              "STOK AKHIR PER BARANG", "-" * 78,
              "%-7s %-28s %6s %6s %6s %8s %8s %8s" % ("Kode", "Nama", "Awal", "Masuk", "Keluar", "Hitung", "KetExcel", "Aplikasi")]
    for kode, nama, aw, m, k, hit, st_x, st_a in tabel:
        lines.append("%-7s %-28s %6s %6s %6s %8s %8s %8s" % (kode, nama[:28], aw, m, k, hit,
                                                              "-" if st_x is None else st_x, "-" if st_a is None else st_a))
    lines += ["", "KETIDAKSESUAIAN STOK AKHIR (keterangan Excel vs hitungan) - data asli TIDAK diubah", "-" * 78]
    if selisih_excel:
        for kode, nama, hit, st_x in selisih_excel:
            lines.append("%s %s: hitungan %s, keterangan Excel %s" % (kode, nama, hit, st_x))
    else:
        lines.append("Tidak ditemukan. Seluruh %d keterangan 'S.Akhir' pada Excel sama dengan hasil perhitungan." % n)
    lines += ["", "MASALAH", "-" * 78] + (problems or ["Tidak ada."])
    lines += ["", "CATATAN DATA", "-" * 78] + notes + [
        "- HPP, lokasi rak, dan pemasok tidak ada pada Excel: dikosongkan (tidak dikarang).",
        "- Keterangan transaksi Excel disimpan apa adanya pada catatan transaksi (keterangan_asli).",
        "- Alasan transaksi: Keluar 'Penjualan Bulan Nov' -> alasan 'Penjualan'; Masuk -> 'Lainnya' (Excel tidak menyebut alasan).",
        "- Transaksi Excel bertanggal 05 & 30 Nov 2026; analisis memakai tanggal acuan %s." % ref_today().isoformat(), "",
        "HASIL AKHIR: %s" % ("LULUS - seluruh data cocok dengan sumber." if ok else "ADA MASALAH - lihat bagian MASALAH."), ""]
    return {"ok": ok, "problems": problems, "notes": notes, "text": "\n".join(lines),
            "counts": {"produk": len(prods), "produk_excel": n, "transaksi_excel": n_masuk + n_keluar,
                       "masuk": n_masuk, "keluar": n_keluar, "selisih_excel": len(selisih_excel)}}


def run_sakinah_migration_tests():
    """python Sakinah_Mart_Inventory.py --test-sakinah  (uji migrasi, idempotensi, validasi, analitik)."""
    global BACKUP_DIR
    tmp = tempfile.mkdtemp(prefix="sakinah_test_")
    old_backup, BACKUP_DIR = BACKUP_DIR, os.path.join(tmp, "backup")
    try:
        path = os.path.join(tmp, "data.json")
        st = Store(path)
        assert len(st.products) == 50, len(st.products)
        assert len([t for t in st.transactions if t["status"] == "Aktif"]) == 100
        rep_ = validate_sakinah_dataset(st)
        assert rep_["ok"], rep_["problems"][:5]
        ids = [t["id"] for t in st.transactions]
        # buka ulang: tidak ada duplikasi, tidak kembali ke contoh
        st2 = Store(path)
        assert len(st2.products) == 50 and [t["id"] for t in st2.transactions] == ids
        assert st2.seed_demo() == 0 and len(st2.transactions) == 100
        assert validate_sakinah_dataset(st2)["ok"]
        # stok akhir sesuai Excel
        for (_n, _k, kode, _nm, _s, _sa, _aw, _mn, _hg, _kv, _ct, s_akhir) in SAKINAH_PRODUCTS:
            assert st2.stock_of(kode) == s_akhir, (kode, st2.stock_of(kode), s_akhir)
        # validasi transaksi tetap berlaku
        try:
            st2.add_transactions([{"kode": "BH001", "jumlah": 999}], "2026-11-30", "Keluar", "Penjualan", user="uji")
            raise AssertionError("Keluar melebihi stok seharusnya ditolak")
        except StockError:
            pass
        # analitik dan ringkasan
        assert sum(st2.status_counts().values()) == 50
        for fn in (st2.reorder_table, st2.abc_analysis, st2.forecast_table, st2.slow_moving, st2.turnover_table):
            fn()
        # migrasi dari berkas lama (Snack Berkah) -> dicadangkan, tidak dicampur, akun dipertahankan
        legacy = os.path.join(tmp, "lama.json")
        with open(legacy, "w", encoding="utf-8") as fh:
            json.dump({"settings": {"nama_usaha": "UMKM Snack Berkah"},
                       "users": [{"username": "pemilik", "nama": "Pemilik", "role": "Admin", "aktif": True,
                                  "password_hash": hash_pw("rahasia1"), "dibuat": now_str(), "terakhir_masuk": ""}],
                       "products": [{"kode": "PJ001", "nama": "Keripik singkong original 100 g", "kategori": "Produk jadi",
                                     "satuan": "Bungkus", "stok_awal": 120, "stok_min": 25, "harga": 8000, "hpp": 4500}],
                       "transactions": [], "suppliers": []}, fh)
        st3 = Store(legacy)
        assert "PJ001" not in st3.products and len(st3.products) == 50
        assert [u["username"] for u in st3.users] == ["pemilik"]
        assert any(f.startswith("pra_migrasi_sakinah_") for f in os.listdir(BACKUP_DIR))
        assert validate_sakinah_dataset(st3)["ok"]
        n_log = sum(1 for e in st3.logs if e["aksi"] == "Migrasi data Sakinah Mart")
        st4 = Store(legacy)
        assert sum(1 for e in st4.logs if e["aksi"] == "Migrasi data Sakinah Mart") == n_log == 1
        assert len(st4.transactions) == 100
        # tanggal acuan analisis
        assert ref_today() >= dt.date(2026, 11, 30)
        print("Tes migrasi Sakinah Mart: SEMUA LULUS (50 barang, 100 transaksi, idempoten, backup, validasi)")
        return True
    finally:
        BACKUP_DIR = old_backup
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__" and "--test-sakinah" in sys.argv:
    run_sakinah_migration_tests()

if __name__ == "__main__" and "--test-validasi-sakinah" in sys.argv:
    _rep = validate_sakinah_dataset(Store())
    print(_rep["text"])
    sys.exit(0 if _rep["ok"] else 1)


HELP_SECTIONS.append(("Data Sakinah Mart (dari Excel)", [
    "Seluruh 50 barang (BH001-SMB050) dan 100 transaksi (Masuk 05 Nov 2026, Keluar 30 Nov 2026) berasal dari "
    "Excel Sakinah Mart dan tercatat melalui modul transaksi, sehingga Dashboard, Kartu stok, Opname, Analisis, "
    "Laporan, dan Ekspor memakai data yang sama.",
    "Kategori utama (Buah, Sabun/Detergen, Food, Non Food, Sembako) ada pada kolom Kategori; kategori turunan "
    "(Pisang, Detergen Bubuk, Mi Instan, dst.) pada kolom Sub-kategori. Satuan asli dipertahankan.",
    "Informasi konversi (mis. 1 dus=12 pcs) tersimpan pada Konversi satuan dan Catatan barang. Keterangan asli "
    "tiap transaksi tersimpan pada catatan transaksi dan ikut pada ekspor format formulir.",
    "HPP, lokasi rak, dan pemasok tidak tersedia pada Excel sehingga dikosongkan; isi sendiri bila diperlukan. "
    "Perkiraan laba kotor ditampilkan n/a selama HPP belum diisi.",
    "Pengaturan > Data & cadangan > 'Validasi data Sakinah Mart' membandingkan database dengan sumber data. "
    "Data lama Snack Berkah (inventori_data.json) tidak pernah dicampur; hanya dicadangkan.",
    "Karena transaksi Excel bertanggal akhir November 2026, selama tanggal sistem masih lebih awal, dashboard dan "
    "analisis memakai tanggal transaksi terakhir sebagai tanggal acuan."] +
    ["Rata-rata (Excel, kolom P:R) - %s: masuk %s; keluar %s" % (r["jenis"], r["stok_masuk"], r["stok_keluar"])
     for r in SAKINAH_RATA_RATA]))

_orig_catalog_sakinah = Palette.catalog


def _catalog_sakinah(self):
    a = self.app
    return _orig_catalog_sakinah(self) + [
        ("✅  Validasi data Sakinah Mart",
         lambda: TextViewer(a.root, "Validasi data Sakinah Mart", validate_sakinah_dataset(a.store)["text"],
                            "Laporan_Validasi_Sakinah_Mart.txt", width=900, height=720))]


Palette.catalog = _catalog_sakinah


# Jalankan hanya setelah seluruh definisi halaman dan override navigasi dimuat.


# =============================================================================
# PENJUALAN ECERAN & KEMASAN — harga dihitung dari data Excel yang tersedia
# Keranjang menyimpan pilihan satuan agar pembelian kardus dan pcs tidak tercampur.
# =============================================================================
def _sm_parse_conversion(product):
    """Ambil faktor dan satuan eceran dari catatan, contoh: 1 dus=12 pcs."""
    raw = str(product.get("konversi") or product.get("catatan") or "").strip()
    m = re.search(r"1\s*([a-zA-Z]+)\s*=\s*(\d+(?:[.,]\d+)?)\s*([a-zA-Z]+)", raw, re.I)
    if not m:
        return None
    pack_token, factor_text, retail_unit = m.groups()
    factor = float(factor_text.replace(",", "."))
    if factor <= 0:
        return None
    return factor, retail_unit.lower(), pack_token.lower()


def _sm_cart_key(code, mode):
    return f"{code}::{mode}"


def _sm_cart_unpack(key):
    if isinstance(key, tuple):
        return str(key[0]), str(key[1])
    parts = str(key).rsplit("::", 1)
    return (parts[0], parts[1]) if len(parts) == 2 else (str(key), "pack")


def _sm_render_products_units(self):
    if not hasattr(self, "grid") or not self.grid.winfo_exists():
        return
    C = self._storefront_colors
    for w in self.grid.winfo_children():
        w.destroy()
    q = self.query.get().strip().casefold()
    cat = self.category.get()
    products = []
    for p in self.store.sorted_products(active_only=True):
        searchable = " ".join(str(p.get(k, "")) for k in ("nama", "kode", "kategori")).casefold()
        if q and q not in searchable:
            continue
        if cat != "Semua kategori" and p.get("kategori") != cat:
            continue
        if self.store.stock_of(p["kode"]) <= 0:
            continue
        if self.only_favorites.get() and p["kode"] not in self.favorites:
            continue
        products.append(p)
    mode = self.sort_mode.get()
    if mode == "Nama A–Z": products.sort(key=lambda x: x.get("nama", "").casefold())
    elif mode == "Harga terendah": products.sort(key=lambda x: int(x.get("harga", 0)))
    elif mode == "Harga tertinggi": products.sort(key=lambda x: int(x.get("harga", 0)), reverse=True)
    elif mode == "Stok terbanyak": products.sort(key=lambda x: self.store.stock_of(x["kode"]), reverse=True)
    if hasattr(self, "catalog_summary"):
        self.catalog_summary.configure(text=f"{len(products)} produk tersedia  •  {len(self.favorites)} favorit")
    if not products:
        empty = tk.Frame(self.grid, bg=C["panel"], padx=px(24), pady=px(28),
                         highlightthickness=1, highlightbackground=C["line"])
        empty.pack(fill="x", padx=px(6), pady=px(8))
        tk.Label(empty, text="Belum ada produk yang cocok", font=F(13, "bold"), fg=C["text"], bg=C["panel"]).pack()
        tk.Label(empty, text="Coba kata kunci lain atau ubah filter kategori/favorit.",
                 font=F(9), fg=C["muted"], bg=C["panel"]).pack(pady=(px(5), 0))
        return
    self.grid.update_idletasks()
    available = max(self.grid.winfo_width(), px(900))
    cols = 3 if available >= px(1050) else (2 if available >= px(650) else 1)
    for col in range(3):
        self.grid.columnconfigure(col, weight=1 if col < cols else 0, uniform="customer-product")
    for i, p in enumerate(products):
        code = p["kode"]
        stock = float(self.store.stock_of(code))
        options = _sm_sale_options(p)
        card = tk.Frame(self.grid, bg=C["panel"], highlightthickness=2, highlightbackground="#DCEDE1", bd=0)
        card.grid(row=i // cols, column=i % cols, sticky="nsew", padx=px(7), pady=px(7))
        visual = tk.Frame(card, bg=C["panel2"], height=px(82)); visual.pack(fill="x", padx=px(10), pady=(px(10), 0)); visual.pack_propagate(False)
        icon = tk.Canvas(visual, width=px(70), height=px(70), bg=C["panel2"], highlightthickness=0, bd=0)
        icon.pack(side="left", padx=px(12), pady=px(6))
        icon.create_oval(px(5), px(5), px(65), px(65), fill="#DDF0E1", outline=C["line"], width=1)
        icon.create_text(px(35), px(35), text="SM", fill=C["gold"], font=F(17, "bold"))
        fav_text = "★" if code in self.favorites else "☆"
        flat_button(visual, fav_text, lambda c=code: self.toggle_favorite(c), bg=C["chip"], fg=C["gold"],
                    font=F(12, "bold"), padx=px(9), pady=px(5)).pack(side="right", padx=px(10), pady=px(10), anchor="n")
        content = tk.Frame(card, bg=C["panel"], padx=px(16), pady=px(13)); content.pack(fill="both", expand=True)
        tk.Label(content, text=p.get("nama", "Produk"), font=F(12, "bold"), fg=C["text"], bg=C["panel"],
                 wraplength=px(300), justify="left", anchor="w").pack(anchor="w", fill="x")
        tk.Label(content, text=f"{p.get('kategori','Barang')} · {p.get('subkategori','')}".strip(" · "),
                 font=F(8), fg=C["muted"], bg=C["panel"], wraplength=px(300), justify="left").pack(anchor="w", pady=(px(4), 0))
        # Pemilih satuan berbentuk kartu/segmented selector, bukan Combobox bawaan.
        unit_section = tk.Frame(content, bg=C["panel"])
        unit_section.pack(fill="x", pady=(px(10), px(5)))
        tk.Label(unit_section, text="Pilih satuan pembelian:", font=F(8, "bold"),
                 fg=C["text"], bg=C["panel"]).pack(anchor="w", pady=(0, px(6)))
        unit_row = tk.Frame(unit_section, bg=C["panel"])
        unit_row.pack(fill="x")
        labels = [o["label"] for o in options]
        mode_var = tk.StringVar(value=labels[0])
        option_buttons = []
        for opt in options:
            selected = opt["label"] == labels[0]
            tile = tk.Frame(unit_row, bg="#EAF8EE" if selected else "#FFFFFF",
                            highlightthickness=1,
                            highlightbackground="#8BCDA0" if selected else C["line"], bd=0)
            tile.pack(side="left", fill="both", expand=True, padx=(0, px(6)))
            caption = ("Dus (1 dus)" if opt["key"] == "pack" and opt["unit"] == "dus" else
                       "Eceran (1 pcs)" if opt["key"] == "each" and opt["unit"] == "pcs" else
                       f"{opt['label']} (1 {opt['unit']})")
            tk.Label(tile, text=caption, font=F(8), fg=C["muted"],
                     bg="#EAF8EE" if selected else "#FFFFFF").pack(pady=(px(7), px(2)))
            tk.Label(tile, text=rupiah(opt["price"]), font=F(9, "bold"), fg=C["text"],
                     bg="#EAF8EE" if selected else "#FFFFFF").pack(pady=(0, px(7)))
            option_buttons.append((opt["label"], tile))
            def choose_unit(label=opt["label"]):
                mode_var.set(label)
                update_unit_display()
            for child in tile.winfo_children():
                child.bind("<Button-1>", lambda _e, fn=choose_unit: fn())
            tile.bind("<Button-1>", lambda _e, fn=choose_unit: fn())
            tile.configure(cursor="hand2")
        price_var = tk.StringVar()
        stock_var = tk.StringVar()
        tk.Label(content, textvariable=price_var, font=F(14, "bold"), fg=C["blue"], bg=C["panel"]).pack(anchor="w", pady=(px(3), 0))
        tk.Label(content, textvariable=stock_var, font=F(8), fg=C["muted"], bg=C["panel"]).pack(anchor="w", pady=(px(2), px(7)))
        row = tk.Frame(content, bg=C["panel"]); row.pack(fill="x", side="bottom")
        qty = tk.IntVar(value=1)
        spin = tk.Spinbox(row, from_=1, to=max(1, int(stock)), textvariable=qty, width=5, font=F(9),
                          relief="flat", bd=0, bg="#F7FBF8", fg="#12301D", buttonbackground="#DDEBE0",
                          highlightthickness=1, highlightbackground=C["line"])
        spin.pack(side="left", ipady=px(4))
        def selected_option(opts=options, mv=mode_var):
            label = mv.get()
            return next((o for o in opts if o["label"] == label), opts[0])
        def update_unit_display(getopt=selected_option, opts=options, qvar=qty, sp=spin,
                                pv=price_var, sv=stock_var, stock_qty=stock, product_unit=p.get("satuan","unit")):
            opt = getopt()
            max_qty = max(1, int(stock_qty / opt["factor"])) if opt["factor"] else 1
            try:
                sp.configure(to=max_qty)
                if int(qvar.get()) > max_qty: qvar.set(max_qty)
            except (ValueError, tk.TclError):
                qvar.set(1)
            pv.set(f"{rupiah(opt['price'])} / {opt['unit']}")
            if opt["key"] == "each":
                sv.set(f"Stok eceran tersedia: {int(stock_qty * opt['pack_count'])} {opt['unit']}")
            else:
                sv.set(f"Stok gudang: {stock_qty:g} {product_unit}")
            # Sorot kartu satuan yang sedang aktif.
            for label, tile in option_buttons:
                active = label == opt["label"]
                bg = "#EAF8EE" if active else "#FFFFFF"
                tile.configure(bg=bg, highlightbackground="#72BD8A" if active else C["line"])
                for child in tile.winfo_children():
                    child.configure(bg=bg)
        update_unit_display()
        flat_button(row, "＋  Tambah", lambda prod=p, q=qty, getopt=selected_option:
                    self.add_cart(prod, q.get(), getopt()), bg=C["blue"], fg="white", font=F(9, "bold"),
                    padx=px(13), pady=px(8)).pack(side="right")


def _sm_add_cart_unit(self, product, qty, option=None):
    try:
        qty = int(qty)
        if qty < 1: raise ValueError
        option = option or _sm_sale_options(product)[0]
        code = product["kode"]
        key = _sm_cart_key(code, option["key"])
        new_qty = int(self.cart.get(key, 0)) + qty
        stock = float(self.store.avail_base(code))
        required_stock = new_qty * float(option["factor"])
        # Pastikan juga total kemasan + eceran dari kode produk yang sama tidak melewati stok.
        other_required = 0.0
        for old_key, old_qty in self.cart.items():
            old_code, old_mode = _sm_cart_unpack(old_key)
            if old_code == code and old_key != key:
                old_opt = next((o for o in _sm_sale_options(product) if o["key"] == old_mode), None)
                if old_opt: other_required += int(old_qty) * float(old_opt["factor"])
        if required_stock + other_required > stock + 1e-9:
            messagebox.showwarning("Stok tidak cukup", "Jumlah pembelian melebihi stok yang tersedia.", parent=self.app.root)
            return
        self.cart[key] = new_qty
        self.update_cart_button()
        Toast.show(self.app.root, f"{product['nama']} ({option['label']}) ditambahkan ke keranjang")
    except (ValueError, tk.TclError, TypeError):
        messagebox.showwarning("Jumlah tidak valid", "Masukkan jumlah berupa bilangan bulat positif.", parent=self.app.root)


def _sm_update_cart_button(self):
    count = sum(int(v) for v in self.cart.values())
    try:
        button = getattr(self, "header_cart_button", None)
        if button is not None and button.winfo_exists():
            button.set_text(str(count))
        nav = getattr(self, "customer_nav_items", {}).get("cart")
        if nav is not None:
            nav[0].set_badge(count)
    except tk.TclError:
        pass


def _sm_show_cart_units(self):
    win = tk.Toplevel(self.app.root); win.title("Keranjang Belanja — Sakinah Mart")
    win.configure(bg=T.BG); win.geometry(f"{px(780)}x{px(600)}"); win.transient(self.app.root)
    outer = tk.Frame(win, bg=T.BG, padx=px(22), pady=px(18)); outer.pack(fill="both", expand=True)
    tk.Label(outer, text="Keranjang Belanja", font=F(19, "bold"), fg=T.TEXT, bg=T.BG).pack(anchor="w")
    listbox = tk.Frame(outer, bg=T.BG); listbox.pack(fill="both", expand=True, pady=px(12))
    total_var = tk.StringVar()
    def refresh():
        for w in listbox.winfo_children(): w.destroy()
        total = 0
        for key, qty in list(self.cart.items()):
            code, mode = _sm_cart_unpack(key); p = self.store.products.get(code)
            if not p: self.cart.pop(key, None); continue
            opt = next((o for o in _sm_sale_options(p) if o["key"] == mode), _sm_sale_options(p)[0])
            line = int(opt["price"]) * int(qty); total += line
            row = tk.Frame(listbox, bg=T.CARD, padx=px(10), pady=px(8)); row.pack(fill="x", pady=px(3))
            tk.Label(row, text=f"{p['nama']}  × {qty} {opt['unit']}", bg=T.CARD, fg=T.TEXT, font=F(10, "bold")).pack(side="left")
            tk.Label(row, text=f"{rupiah(opt['price'])} × {qty} = {rupiah(line)}", bg=T.CARD, fg=T.TEXT, font=F(9)).pack(side="right", padx=px(10))
            flat_button(row, "Hapus", lambda k=key: (self.cart.pop(k, None), refresh()), bg=T.DANGER_SOFT,
                        fg=T.DANGER, font=F(8, "bold"), padx=px(8), pady=px(4)).pack(side="right")
        total_var.set("Total pesanan: " + rupiah(total)); self.update_cart_button()
    refresh()
    tk.Label(outer, textvariable=total_var, font=F(15, "bold"), fg=T.PRIMARY, bg=T.BG).pack(anchor="e", pady=px(8))
    buttons = tk.Frame(outer, bg=T.BG); buttons.pack(fill="x")
    flat_button(buttons, "Lanjut Checkout", lambda: self.checkout(win), bg=T.PRIMARY, fg="white",
                font=F(10, "bold"), padx=px(16), pady=px(9)).pack(side="right")
    flat_button(buttons, "Tutup", win.destroy, bg=T.CHIP, fg=T.TEXT, font=F(10),
                padx=px(16), pady=px(9)).pack(side="right", padx=px(8))


def _sm_checkout_units_with_vouchers(self, parent):
    if not self.cart:
        messagebox.showinfo("Keranjang kosong", "Tambahkan produk sebelum checkout.", parent=parent); return
    win = tk.Toplevel(self.app.root); win.title("Checkout Pesanan — Sakinah Mart")
    win.configure(bg=T.BG); win.geometry(f"{px(560)}x{px(700)}"); win.minsize(px(500), px(600)); win.transient(parent)
    outer = tk.Frame(win, bg=T.BG, padx=px(18), pady=px(14)); outer.pack(fill="both", expand=True)
    box = tk.Frame(outer, bg=T.CARD, padx=px(20), pady=px(18)); box.pack(fill="both", expand=True)
    tk.Label(box, text="Data Pemesan & Voucher", font=F(17, "bold"), fg=T.TEXT, bg=T.CARD).pack(anchor="w", pady=(0, px(10)))
    name=tk.StringVar(); phone=tk.StringVar(); address=tk.StringVar(); notes=tk.StringVar()
    for label,var in [("Nama pemesan *",name),("Nomor kontak",phone),("Alamat / lokasi pengambilan *",address),("Catatan (opsional)",notes)]:
        tk.Label(box,text=label,font=F(9,"bold"),fg=T.TEXT,bg=T.CARD).pack(anchor="w",pady=(px(5),px(2)))
        styled_entry(box,var,width=42,font=F(10)).pack(fill="x",ipady=px(3))
    account=self._current_customer()
    active_vouchers=[v for v in (_sb_customer_vouchers(self,account) if account else [])
                     if v.get("status")=="available" and str(v.get("expires_at","9999-12-31"))[:10]>=today_iso()]
    usable=min(15,len(active_vouchers)); voucher_var=tk.StringVar(value="0")
    vf=tk.Frame(box,bg=T.CARD); vf.pack(fill="x",pady=(px(9),px(3)))
    tk.Label(vf,text="Voucher diskon (maks. 15%)",font=F(9,"bold"),fg=T.TEXT,bg=T.CARD).pack(anchor="w")
    tk.Label(vf,text=f"Tersedia {len(active_vouchers)} voucher 1%." if usable else "Tidak ada voucher aktif; pesanan tetap dapat dilanjutkan.",
             font=F(8),fg=T.MUTED,bg=T.CARD).pack(anchor="w",pady=(px(2),px(3)))
    combo=ttk.Combobox(vf,textvariable=voucher_var,values=["0"]+[str(i) for i in range(1,usable+1)],state="readonly",width=8,font=F(9)); combo.pack(anchor="w")
    total_var=tk.StringVar(); tk.Label(box,textvariable=total_var,font=F(10,"bold"),fg=T.PRIMARY,bg=T.CARD,justify="left").pack(anchor="w",pady=(px(8),px(4)))
    def build_lines(validate=True):
        lines=[]; subtotal=0; used_by_code={}
        for key,qty in self.cart.items():
            code,mode=_sm_cart_unpack(key); p=self.store.products.get(code)
            if not p or not p.get("aktif",True): raise ValueError(f"Produk {code} tidak tersedia.")
            opts=_sm_sale_options(p); opt=next((o for o in opts if o["key"]==mode),opts[0])
            stock=float(self.store.avail_base(code))
            used_by_code[code]=used_by_code.get(code,0.0)+int(qty)*float(opt["factor"])
            line_total=int(opt["price"])*int(qty); subtotal+=line_total
            lines.append({"kode":code,"nama":p["nama"],"jumlah":int(qty),"satuan":opt["unit"],
                          "jumlah_stok":int(qty)*float(opt["factor"]),"satuan_stok":p.get("satuan","unit"),
                          "harga":int(opt["price"]),"harga_satuan_stok":int(p.get("harga",0)),
                          "mode":opt["key"],"jenis_pembelian":opt["label"],"faktor_konversi":(1.0/float(opt["factor"]) if opt["factor"] else 1),
                          "subtotal":line_total})
        if validate:
            for code,needed in used_by_code.items():
                if needed>float(self.store.avail_base(code))+1e-6:
                    raise ValueError(f"Stok {self.store.products.get(code,{}).get('nama',code)} berubah/tidak cukup.")
        return lines,subtotal
    def calc_total(*_):
        try:
            _,subtotal=build_lines(False); count=min(15,max(0,int(voucher_var.get())))
            discount=subtotal*count//100
            total_var.set(f"Subtotal: {rupiah(subtotal)}\nDiskon: {count}% (−{rupiah(discount)})\nTotal bayar: {rupiah(subtotal-discount)}")
        except Exception as exc: total_var.set(str(exc))
    combo.bind("<<ComboboxSelected>>",calc_total); calc_total()
    tk.Label(box,text="Harga eceran dihitung dari harga kemasan ÷ isi kemasan sesuai data inventaris. Pesanan menunggu konfirmasi staf.",
             font=F(8),fg=T.MUTED,bg=T.CARD,wraplength=px(450),justify="left").pack(anchor="w",pady=(px(5),px(8)))
    def submit():
        nm,addr=name.get().strip(),address.get().strip()
        if not nm or not addr:
            messagebox.showwarning("Data belum lengkap","Nama dan alamat/lokasi pengambilan wajib diisi.",parent=win); return
        try: lines,subtotal=build_lines(True)
        except ValueError as exc:
            messagebox.showwarning("Stok berubah",str(exc),parent=win); return
        try: count=min(15,max(0,int(voucher_var.get())))
        except ValueError: count=0
        vouchers_now=[v for v in (_sb_customer_vouchers(self,account) if account else [])
                      if v.get("status")=="available" and str(v.get("expires_at","9999-12-31"))[:10]>=today_iso()]
        if count>len(vouchers_now) or count>15:
            messagebox.showwarning("Voucher berubah","Jumlah voucher aktif berubah. Periksa kembali.",parent=win); return
        discount=subtotal*count//100; total=max(0,subtotal-discount); used=vouchers_now[:count]
        oid="CUS-"+dt.datetime.now().strftime("%Y%m%d-%H%M%S-")+str(random.randint(100,999))
        order={"id":oid,"waktu":now_str(),"tanggal":today_iso(),"nama":nm,"kontak":phone.get().strip(),
               "alamat":addr,"catatan":notes.get().strip(),"items":lines,"subtotal":subtotal,
               "discount_percent":count,"discount_amount":discount,"voucher_ids":[v.get("voucher_id") for v in used],
               "total":total,"status":"Menunggu konfirmasi","sumber":"Etalase pelanggan",
               "username":(account.get("username","") if account else ""),
               "riwayat":[{"waktu":now_str(),"status":"Menunggu konfirmasi","oleh":"Pelanggan","catatan":"Pesanan dibuat"}]}
        if not hasattr(self.store,"customer_orders"): self.store.customer_orders=[]
        old_len=len(self.store.customer_orders); previous=[v.get("status") for v in used]
        self.store.customer_orders.append(order)
        for v in used: v["status"]="used"; v["used_at"]=now_str(); v["order_id"]=oid
        self.store.log_event("Pelanggan","Pesanan pelanggan dibuat",f"{oid}, subtotal {subtotal}, diskon {count}%, total {total}")
        if not self.store.save():
            del self.store.customer_orders[old_len:]
            for v,st in zip(used,previous): v["status"]=st; v.pop("used_at",None); v.pop("order_id",None)
            messagebox.showerror("Gagal menyimpan","Pesanan belum tersimpan. Silakan coba lagi.",parent=win); return
        self.cart.clear(); win.destroy()
        try: parent.destroy()
        except tk.TclError: pass
        messagebox.showinfo("Pesanan tercatat",f"Pesanan berhasil dicatat.\nNomor: {oid}\nSubtotal: {rupiah(subtotal)}\nDiskon: {count}%\nTotal: {rupiah(total)}\n\nStaf akan mengonfirmasi pesananmu. Pantau statusnya di menu Pesanan Saya.",parent=self.app.root)
        self.app.show_customer_home()
    actions=tk.Frame(box,bg=T.CARD); actions.pack(fill="x",pady=(px(7),0))
    flat_button(actions,"Batal",win.destroy,bg=T.CHIP,fg=T.TEXT,font=F(9),padx=px(12),pady=px(8)).pack(side="right",padx=(px(6),0))
    flat_button(actions,"Konfirmasi Pesanan",submit,bg=T.PRIMARY,fg="white",font=F(9,"bold"),padx=px(13),pady=px(8)).pack(side="right")


CustomerStorefront.render_products = _sm_render_products_units
CustomerStorefront.add_cart = _sm_add_cart_unit
CustomerStorefront.update_cart_button = _sm_update_cart_button
CustomerStorefront.show_cart = _sm_show_cart_units
CustomerStorefront.checkout = _sm_checkout_units_with_vouchers


# ==============================================================================
#  SISTEM DESAIN KATALOG (SK)
#  Komponen bersudut membulat yang dipakai etalase pelanggan: ikon vektor,
#  tombol, kartu satuan, stepper jumlah, chip kategori, menu samping, dan kartu
#  produk. Semua digambar di Canvas sehingga tampil sama di Windows/macOS/Linux.
# ==============================================================================
SK = {
    "white": "#FFFFFF", "bg": "#F5F9F5", "soft": "#E8F4EC", "soft2": "#D6ECDD", "hover": "#F1F7F3",
    "line": "#E2EBE4", "line2": "#CBE0D1", "text": "#153D2B", "body": "#41584B", "muted": "#718078",
    "green": "#0A8340", "green_hover": "#08702F", "deep": "#0C5A30", "deep_hover": "#094A27",
    "danger": "#C62828", "danger_soft": "#FDEEEE", "danger_line": "#F1CACA",
}

_SK_ICON_CACHE = {}


def _sk_rgb(color):
    color = color.lstrip("#")
    return tuple(int(color[i:i + 2], 16) for i in (0, 2, 4))


def sk_icon_pil(name, size, color, circle=None):
    """Ikon garis pada kisi 24x24, digambar 8x lalu diperkecil agar halus (antialias).
    circle: warna lingkaran latar bila ikon dipakai sebagai lencana bulat."""
    from PIL import ImageDraw
    S = 8
    n = int(size) * S
    img = Image.new("RGBA", (n, n), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    if circle:
        d.ellipse((0, 0, n - 1, n - 1), fill=_sk_rgb(circle) + (255,))
        inner = 0.54
    else:
        inner = 1.0
    k = n * inner / 24.0
    off = n * (1 - inner) / 2.0
    col = _sk_rgb(color) + (255,)
    w = max(2, int(round(1.8 * k)))

    def P(*pts):
        return [(off + x * k, off + y * k) for x, y in zip(pts[0::2], pts[1::2])]

    def line(*pts):
        path = P(*pts)
        d.line(path, fill=col, width=w, joint="curve")
        for x, y in path:
            d.ellipse((x - w / 2, y - w / 2, x + w / 2, y + w / 2), fill=col)

    def rrect(x1, y1, x2, y2, r):
        d.rounded_rectangle((off + x1 * k, off + y1 * k, off + x2 * k, off + y2 * k),
                            radius=r * k, outline=col, width=w)

    def dot(cx, cy, r, fill=True):
        box = (off + (cx - r) * k, off + (cy - r) * k, off + (cx + r) * k, off + (cy + r) * k)
        if fill:
            d.ellipse(box, fill=col)
        else:
            d.ellipse(box, outline=col, width=w)

    def arc(x1, y1, x2, y2, a0, a1):
        d.arc((off + x1 * k, off + y1 * k, off + x2 * k, off + y2 * k), a0, a1, fill=col, width=w)

    def heart(filled):
        pts = []
        for i in range(60):
            t = 2 * math.pi * i / 60
            hx = 16 * math.sin(t) ** 3
            hy = -(13 * math.cos(t) - 5 * math.cos(2 * t) - 2 * math.cos(3 * t) - math.cos(4 * t))
            pts.append((12 + hx * 0.62, 11.2 + hy * 0.62))
        flat = [c for p in pts for c in p]
        if filled:
            d.polygon(P(*flat), fill=col)
        else:
            line(*(flat + flat[:2]))

    if name == "cart":
        line(2.5, 4, 5, 4, 7, 15, 18.5, 15, 20.5, 7.5, 6, 7.5)
        dot(9, 19.5, 1.5)
        dot(17, 19.5, 1.5)
    elif name == "bag":
        rrect(4, 8, 20, 21, 2.5)
        arc(8, 3, 16, 13, 180, 360)
    elif name == "grid":
        for x in (4, 13.5):
            for y in (4, 13.5):
                rrect(x, y, x + 6.5, y + 6.5, 1.8)
    elif name == "user":
        dot(12, 8, 4, False)
        arc(4.5, 14, 19.5, 30, 195, 345)
    elif name == "home":
        line(3.5, 11, 12, 3.8, 20.5, 11)
        line(5.5, 9.5, 5.5, 20, 18.5, 20, 18.5, 9.5)
        rrect(10, 13.5, 14, 20, 0.8)
    elif name == "receipt":
        line(6, 3, 18, 3, 18, 21, 15, 19, 12, 21, 9, 19, 6, 21, 6, 3)
        line(9.5, 8, 14.5, 8)
        line(9.5, 12, 14.5, 12)
    elif name == "heart":
        heart(False)
    elif name == "heart_fill":
        heart(True)
    elif name == "gift":
        rrect(4, 10.5, 20, 21, 1.5)
        rrect(3, 7, 21, 10.5, 1)
        line(12, 7, 12, 21)
        line(12, 7, 8.5, 3.5, 6.5, 5.5, 8, 7)
        line(12, 7, 15.5, 3.5, 17.5, 5.5, 16, 7)
    elif name == "help":
        dot(12, 12, 9, False)
        arc(8.8, 7.2, 15.2, 13.2, 180, 410)
        line(12, 13.2, 12, 14.6)
        dot(12, 17.2, 0.9)
    elif name == "gear":
        dot(12, 12, 3.2, False)
        dot(12, 12, 7, False)
        for i in range(8):
            a = math.radians(i * 45)
            line(12 + 7.6 * math.cos(a), 12 + 7.6 * math.sin(a), 12 + 10 * math.cos(a), 12 + 10 * math.sin(a))
    elif name == "search":
        dot(10.5, 10.5, 6.5, False)
        line(15.3, 15.3, 20.5, 20.5)
    elif name == "plus":
        line(12, 5, 12, 19)
        line(5, 12, 19, 12)
    elif name == "minus":
        line(5, 12, 19, 12)
    elif name == "power":
        arc(4.5, 4.5, 19.5, 19.5, -50, 230)
        line(12, 3, 12, 11.5)
    elif name == "chevron_down":
        line(6, 9, 12, 15, 18, 9)
    elif name == "chevron_left":
        line(14.5, 6, 8.5, 12, 14.5, 18)
    elif name == "chevron_right":
        line(9.5, 6, 15.5, 12, 9.5, 18)
    elif name == "chevrons_left":
        line(12.5, 6, 6.5, 12, 12.5, 18)
        line(19, 6, 13, 12, 19, 18)
    elif name == "chevrons_right":
        line(5, 6, 11, 12, 5, 18)
        line(11.5, 6, 17.5, 12, 11.5, 18)
    elif name == "check":
        line(5, 12.5, 10, 17.5, 19.5, 7)
    elif name == "close":
        line(6.5, 6.5, 17.5, 17.5)
        line(17.5, 6.5, 6.5, 17.5)
    elif name == "arrow":
        line(4.5, 12, 19, 12)
        line(13, 6, 19, 12, 13, 18)
    elif name == "tag":
        line(3.5, 12, 3.5, 4.5, 4.5, 3.5, 12, 3.5, 21, 12.5, 12.5, 21, 3.5, 12)
        dot(8, 8, 1.4)
    elif name == "sembako":
        line(8, 4, 16, 4, 18, 8, 19.5, 20, 4.5, 20, 6, 8, 8, 4)
        line(6, 8, 18, 8)
        line(10, 13, 14, 13)
    elif name == "basket":
        line(3, 10, 21, 10)
        line(5, 10, 7, 20, 17, 20, 19, 10)
        line(9, 10, 12, 4, 15, 10)
        line(9.5, 14, 9.5, 17)
        line(14.5, 14, 14.5, 17)
    elif name == "bottle":
        rrect(5, 8, 11.5, 21, 1.8)
        line(7, 8, 7, 5.5, 9.5, 5.5, 9.5, 8)
        rrect(13.5, 4, 19.5, 21, 1.8)
        line(15, 4, 15, 2.5, 18, 2.5, 18, 4)
    elif name == "leaf":
        line(5, 19, 8, 12, 14, 8, 20, 5, 19, 12, 15, 17, 9, 18, 5, 19)
        line(5, 19, 12, 12)
    elif name == "box":
        line(3.5, 7.5, 12, 3.5, 20.5, 7.5, 20.5, 16.5, 12, 20.5, 3.5, 16.5, 3.5, 7.5)
        line(3.5, 7.5, 12, 11.5, 20.5, 7.5)
        line(12, 11.5, 12, 20.5)
    else:
        dot(12, 12, 8, False)
    return img.resize((int(size), int(size)), Image.LANCZOS)


def sk_icon(name, size, color, circle=None):
    """PhotoImage ikon; None bila Pillow tidak ada (pemanggil memakai teks cadangan)."""
    if not PIL_OK:
        return None
    key = (name, int(size), color, circle)
    if key not in _SK_ICON_CACHE:
        try:
            _SK_ICON_CACHE[key] = ImageTk.PhotoImage(sk_icon_pil(name, int(size), color, circle))
        except Exception:
            _SK_ICON_CACHE[key] = None
    return _SK_ICON_CACHE[key]


_SK_CATEGORY_ICONS = (("sembako", "sembako"), ("buah", "leaf"), ("food", "basket"), ("makanan", "basket"),
                      ("sabun", "bottle"), ("detergen", "bottle"), ("non food", "home"), ("rumah", "home"))


def sk_category_icon(name):
    low = str(name or "").casefold()
    for key, icon in _SK_CATEGORY_ICONS:
        if key in low:
            return icon
    return "box"


def sk_fmt_qty(value):
    """Angka stok yang rapi: 15 -> '15', 2.5 -> '2,5', 1500 -> '1.500'."""
    try:
        value = float(value)
    except (TypeError, ValueError):
        return "0"
    if abs(value - round(value)) < 1e-9:
        return f"{int(round(value)):,}".replace(",", ".")
    return f"{value:,.1f}".replace(",", "X").replace(".", ",").replace("X", ".")


_SK_IMG_CACHE = {}

# Peta eksplisit berdasarkan KODE PRODUK, bukan posisi kartu / urutan produk.
# Sumber: gambar yang dikirim pengguna; 3 produk tanpa gambar tetap memakai ikon kategori.
SK_PRODUCT_PHOTOS = {
    'BH001': 'pisang_cavendish.png',
    'BH002': 'apel_fuji.png',
    'BH003': 'jeruk_medan.png',
    'BH004': 'pir_century.png',
    'BH005': 'semangka_merah.png',
    'DET006': 'rinso_anti_noda_770g.png',
    'DET007': 'daia_bunga_1_8kg.png',
    'DET008': 'soklin_liquid_750ml.png',
    'DET009': 'gentle_gen_700ml.png',
    'DET010': 'lifebuoy_body_wash_450ml.png',
    'DET011': 'sunlight_jeruk_nipis_755ml.png',
    'DET012': 'mama_lemon_780ml.png',
    'DET013': 'downy_mystique_900ml.png',
    'DET014': 'molto_pewangi_820ml.png',
    'DET015': 'wipol_karbol_780ml.png',
    'FOD016': 'indomie_goreng.png',
    'FOD017': 'indomie_kari_ayam.png',
    'FOD018': 'aqua_600ml.png',
    'FOD019': 'le_minerale_600ml.png',
    'FOD020': 'teh_pucuk_harum_350ml.png',
    'FOD021': 'ultra_milk_coklat_250ml.png',
    'FOD022': 'sari_roti_tawar.png',
    'FOD023': 'roma_kelapa_300g.png',
    'FOD024': 'oreo_original_133g.png',
    'FOD025': 'tango_wafer_coklat_130g.png',
    'FOD026': 'chitato_sapi_panggang_68g.png',
    'FOD027': 'taro_net_65g.png',
    'FOD028': 'silverqueen_cashew_62g.jpg',
    'FOD029': 'beng_beng_share_it_300g.jpg',
    'FOD030': 'bear_brand_189ml.jpg',
    'NFD031': 'paseo_smart_tissue_250s.png',
    'NFD032': 'pepsodent_pencegah_190g.png',
    'NFD033': 'ciptadent_sikat_gigi.png',
    'NFD034': 'charm_cooling_fresh.png',
    'NFD035': 'baygon_aerosol_600ml.png',
    'NFD036': 'stella_air_freshener.png',
    'NFD037': 'mitu_baby_wipes.png',
    'NFD038': 'kapas_selection_50g.png',
    'NFD039': 'hansaplast_amplop.png',
    'NFD040': 'zwitsal_baby_bath_200ml.png',
    'SMB041': 'beras_sania_premium_5kg.png',
    'SMB042': 'beras_rojo_lele_5kg.png',
    'SMB043': 'bimoli_minyak_goreng_2l.png',
    'SMB044': 'sunco_minyak_goreng_2l.png',
    'SMB045': 'gulaku_gula_pasir_1kg.png',
    'SMB046': 'segitiga_biru_terigu_1kg.png',
    'SMB047': 'telur_ayam_negeri.png',
    'SMB048': 'garam_kapal_500g.png',
    'SMB049': 'bango_kecap_manis_520ml.png',
    'SMB050': 'abc_saus_sambal_380ml.png',
}
PRODUCT_PHOTO_DIR = os.path.join(BASE_DIR, "assets", "produk")


def sk_product_image(code, size, radius, bg):
    """Ambil foto menurut SKU dari assets/produk menggunakan Pillow."""
    filename = SK_PRODUCT_PHOTOS.get(str(code))
    if not filename or not PIL_OK:
        return None

    # Terima PNG, JPG/JPEG, WEBP, atau AVIF tanpa mengganti ekstensi manual.
    stem = os.path.splitext(filename)[0]
    folder = PRODUCT_PHOTO_DIR
    path = next((os.path.join(folder, stem + ext)
                 for ext in ('.png', '.jpg', '.jpeg', '.webp', '.avif')
                 if os.path.isfile(os.path.join(folder, stem + ext))), None)
    if not path:
        return None

    side = max(1, int(size))
    key = (str(code), side, int(radius), bg, path, os.path.getmtime(path))
    if key in _SK_IMG_CACHE:
        return _SK_IMG_CACHE[key]
    try:
        from PIL import ImageDraw, ImageOps
        with Image.open(path) as source:
            image = ImageOps.contain(source.convert('RGBA'),
                                     (max(1, side - side // 12),) * 2,
                                     Image.Resampling.LANCZOS)
        canvas = Image.new('RGBA', (side, side), bg)
        canvas.alpha_composite(image, ((side - image.width) // 2,
                                       (side - image.height) // 2))
        mask = Image.new('L', (side, side), 0)
        ImageDraw.Draw(mask).rounded_rectangle(
            (0, 0, side - 1, side - 1), radius=max(0, int(radius)), fill=255)
        canvas.putalpha(mask)
        result = ImageTk.PhotoImage(canvas)
        if len(_SK_IMG_CACHE) >= 150:
            _SK_IMG_CACHE.clear()
        _SK_IMG_CACHE[key] = result
        return result
    except (OSError, ValueError, tk.TclError) as exc:
        print(f'[Gambar produk] Gagal memuat {path}: {exc}', file=sys.stderr)
        return None


def sk_avatar_image(account, size):
    """Avatar bulat: foto profil, atau lingkaran putih berinisial/ikon orang."""
    if not PIL_OK:
        return None
    try:
        from PIL import ImageDraw, ImageFont
        S = 4
        n = int(size) * S
        base = None
        if account and account.get("photo"):
            path = account.get("photo")
            if not os.path.isabs(path):
                path = os.path.join(BASE_DIR, path)
            if os.path.isfile(path):
                with Image.open(path) as im:
                    im = im.convert("RGB")
                    w, h = im.size
                    side = min(w, h)
                    im = im.crop(((w - side) // 2, (h - side) // 2, (w + side) // 2, (h + side) // 2))
                    base = im.resize((n, n), Image.LANCZOS).convert("RGBA")
        if base is None:
            base = Image.new("RGBA", (n, n), (255, 255, 255, 255))
            initial = ((account.get("nama") or account.get("username") or "P")[0].upper() if account else "")
            if initial:
                font = None
                for name in ("arialbd.ttf", "Arial Bold.ttf", "DejaVuSans-Bold.ttf", "arial.ttf"):
                    try:
                        font = ImageFont.truetype(name, int(n * 0.5))
                        break
                    except Exception:
                        continue
                draw = ImageDraw.Draw(base)
                if font is not None:
                    box = draw.textbbox((0, 0), initial, font=font)
                    draw.text(((n - (box[2] - box[0])) / 2 - box[0], (n - (box[3] - box[1])) / 2 - box[1]),
                              initial, fill=_sk_rgb(SK["green"]) + (255,), font=font)
                else:
                    initial = ""
            if not initial:
                glyph = sk_icon_pil("user", int(size), SK["green"]).resize((n, n), Image.LANCZOS)
                scaled = glyph.resize((int(n * 0.62), int(n * 0.62)), Image.LANCZOS)
                base.alpha_composite(scaled, ((n - scaled.width) // 2, (n - scaled.height) // 2))
        mask = Image.new("L", (n, n), 0)
        ImageDraw.Draw(mask).ellipse((0, 0, n - 1, n - 1), fill=255)
        base.putalpha(mask)
        return ImageTk.PhotoImage(base.resize((int(size), int(size)), Image.LANCZOS))
    except Exception:
        return None


def _sk_parent_bg(master, default):
    try:
        return master.cget("bg")
    except tk.TclError:
        return default


def _sk_measure(font, text):
    return tkfont.Font(font=font).measure(text)


def _sk_fit_text(font, text, max_width):
    """Potong teks dengan '…' agar muat pada max_width piksel."""
    text = str(text)
    if _sk_measure(font, text) <= max_width:
        return text
    while len(text) > 1 and _sk_measure(font, text + "…") > max_width:
        text = text[:-1]
    return text.rstrip() + "…"


def sk_bind_hover(root_widget, on_enter, on_leave):
    """Hover untuk sebuah wadah beserta seluruh anaknya, tanpa kedip saat kursor pindah antar-anak."""
    def safe(fn):
        try:
            fn()
        except tk.TclError:
            pass

    def inside():
        try:
            x, y = root_widget.winfo_pointerxy()
            widget = root_widget.winfo_containing(x, y)
        except (tk.TclError, KeyError):
            return False
        while widget is not None:
            if widget is root_widget:
                return True
            widget = getattr(widget, "master", None)
        return False

    def check():
        if not inside():
            safe(on_leave)

    def enter(_e=None):
        safe(on_enter)

    def leave(_e=None):
        try:
            root_widget.after(40, check)
        except tk.TclError:
            pass

    def bind_tree(widget):
        widget.bind("<Enter>", enter, add="+")
        widget.bind("<Leave>", leave, add="+")
        for child in widget.winfo_children():
            bind_tree(child)

    bind_tree(root_widget)


class PillButton(tk.Canvas):
    """Tombol bersudut membulat: ikon opsional di kiri, panah opsional di kanan.
    kind: primary | deep | outline | ghost | danger."""

    KINDS = {
        "primary": dict(fill=SK["green"], hover=SK["green_hover"], fg="#FFFFFF", edge=SK["green"]),
        "deep": dict(fill=SK["deep"], hover=SK["deep_hover"], fg="#FFFFFF", edge=SK["deep"]),
        "outline": dict(fill="#FFFFFF", hover=SK["soft"], fg=SK["green"], edge=SK["green"]),
        "ghost": dict(fill="#FFFFFF", hover=SK["soft"], fg=SK["text"], edge=SK["line2"]),
        "danger": dict(fill="#FFFFFF", hover=SK["danger_soft"], fg=SK["danger"], edge=SK["danger_line"]),
    }

    def __init__(self, master, text="", command=None, kind="primary", icon=None, arrow=False,
                 font=None, padx=20, height=44, radius=12, min_width=0, icon_size=18):
        super().__init__(master, bg=_sk_parent_bg(master, SK["white"]), highlightthickness=0, bd=0,
                         cursor="hand2")
        self.text, self.command = text, command
        self.style = dict(self.KINDS.get(kind, self.KINDS["primary"]))
        self.radius = px(radius)
        self.font = font or F(10, "bold")
        self._isz, self._gap, self._padx = px(icon_size), px(8), px(padx)
        self._icon = sk_icon(icon, self._isz, self.style["fg"]) if icon else None
        self._arrow = sk_icon("arrow", px(16), self.style["fg"]) if arrow else None
        self._hover = False
        self._min_width = px(min_width)
        self._cw, self._ch = self._natural_width(), px(height)
        self.configure(width=self._cw, height=self._ch)
        self.bind("<Configure>", self._on_configure)
        self.bind("<Enter>", lambda _e: self._set_hover(True))
        self.bind("<Leave>", lambda _e: self._set_hover(False))
        self.bind("<ButtonRelease-1>", self._release)
        self._draw()

    def _content_width(self):
        width = _sk_measure(self.font, self.text)
        if self._icon:
            width += self._isz + self._gap
        if self._arrow:
            width += px(16) + self._gap
        return width

    def _natural_width(self):
        return int(max(self._min_width, self._padx * 2 + self._content_width()))

    def _on_configure(self, event):
        self._cw, self._ch = max(int(event.width), 4), max(int(event.height), 4)
        self._draw()

    def _set_hover(self, flag):
        self._hover = flag
        self._draw()

    def set_text(self, text):
        self.text = str(text)
        self.configure(width=self._natural_width())
        self._draw()

    def _draw(self):
        self.delete("all")
        fill = self.style["hover"] if self._hover else self.style["fill"]
        round_rect(self, 1, 1, self._cw - 1, self._ch - 1, self.radius, fill=fill, outline=self.style["edge"])
        x = (self._cw - self._content_width()) / 2.0
        cy = self._ch / 2.0
        if self._icon:
            self.create_image(x, cy, image=self._icon, anchor="w")
            x += self._isz + self._gap
        self.create_text(x, cy, text=self.text, font=self.font, fill=self.style["fg"], anchor="w")
        if self._arrow:
            x += _sk_measure(self.font, self.text) + self._gap
            self.create_image(x, cy, image=self._arrow, anchor="w")

    def _release(self, event):
        if 0 <= event.x <= self._cw and 0 <= event.y <= self._ch and self.command:
            self.command()


class IconButton(tk.Canvas):
    """Tombol ikon bulat (mis. favorit)."""

    def __init__(self, master, icon, command=None, size=36, color=None, fill=None, hover=None, icon_size=17):
        super().__init__(master, bg=_sk_parent_bg(master, SK["white"]), highlightthickness=0, bd=0,
                         width=px(size), height=px(size), cursor="hand2")
        self._sz, self.command = px(size), command
        self.color = color or SK["green"]
        self.fill, self.hover_fill = fill or SK["soft"], hover or SK["soft2"]
        self._isz, self._icon_name, self._hover = px(icon_size), icon, False
        self.bind("<Enter>", lambda _e: self._set_hover(True))
        self.bind("<Leave>", lambda _e: self._set_hover(False))
        self.bind("<ButtonRelease-1>", self._release)
        self._draw()

    def _set_hover(self, flag):
        self._hover = flag
        self._draw()

    def set_icon(self, icon, color=None):
        self._icon_name = icon
        if color:
            self.color = color
        self._draw()

    def _draw(self):
        self.delete("all")
        s = self._sz
        self.create_oval(1, 1, s - 1, s - 1, fill=self.hover_fill if self._hover else self.fill, outline="")
        img = sk_icon(self._icon_name, self._isz, self.color)
        if img is not None:
            self.create_image(s / 2, s / 2, image=img)
        else:
            self.create_text(s / 2, s / 2, text="♥" if "fill" in self._icon_name else "♡", fill=self.color,
                             font=F(11, "bold"))

    def _release(self, event):
        if 0 <= event.x <= self._sz and 0 <= event.y <= self._sz and self.command:
            self.command()


class PillLabel(tk.Canvas):
    """Lencana teks kecil bersudut membulat (mis. 'Stok gudang: 15 dus')."""

    def __init__(self, master, text="", fg=None, fill=None, font=None, padx=10, pady=4):
        super().__init__(master, bg=_sk_parent_bg(master, SK["white"]), highlightthickness=0, bd=0)
        self.fg, self.fill = fg or SK["deep"], fill or SK["soft"]
        self.font = font or F(8, "bold")
        self._padx, self._pady = px(padx), px(pady)
        self.set_text(text)

    def set_text(self, text):
        self.text = str(text)
        height = tkfont.Font(font=self.font).metrics("linespace") + self._pady * 2
        width = _sk_measure(self.font, self.text) + self._padx * 2
        self.configure(width=width, height=height)
        self.delete("all")
        round_rect(self, 0, 0, width, height, height / 2.0, fill=self.fill, outline=self.fill)
        self.create_text(width / 2.0, height / 2.0, text=self.text, font=self.font, fill=self.fg)


class UnitTile(tk.Canvas):
    """Kartu pilihan satuan pembelian (Dus / Pcs / Kg ...): judul, harga, dan catatan isi."""

    def __init__(self, master, title, price, note="", selected=False, command=None, height=78):
        super().__init__(master, bg=_sk_parent_bg(master, SK["white"]), highlightthickness=0, bd=0,
                         height=px(height), cursor="hand2")
        self.title, self.price, self.note = title, price, note
        self.selected, self.command, self._hover = bool(selected), command, False
        self._cw, self._ch = px(150), px(height)
        self.configure(width=self._cw)
        self.bind("<Configure>", self._on_configure)
        self.bind("<Enter>", lambda _e: self._set_hover(True))
        self.bind("<Leave>", lambda _e: self._set_hover(False))
        self.bind("<ButtonRelease-1>", self._release)
        self._draw()

    def _on_configure(self, event):
        self._cw, self._ch = max(int(event.width), 20), max(int(event.height), 20)
        self._draw()

    def _set_hover(self, flag):
        self._hover = flag
        self._draw()

    def set_selected(self, flag):
        self.selected = bool(flag)
        self._draw()

    def _draw(self):
        self.delete("all")
        w, h, sel = self._cw, self._ch, self.selected
        fill = SK["soft"] if sel else (SK["hover"] if self._hover else SK["white"])
        edge = SK["green"] if sel else (SK["line2"] if not self._hover else SK["green"])
        round_rect(self, 2, 2, w - 2, h - 2, px(14), fill=fill, outline=edge, width=2 if sel else 1)
        title_font, price_font, note_font = F(9), F(11, "bold"), F(8)
        pad = px(26)
        title = _sk_fit_text(title_font, self.title, w - pad * 2)
        if self.note:
            self.create_text(w / 2, h * 0.23, text=title, font=title_font,
                             fill=SK["deep"] if sel else SK["body"])
            self.create_text(w / 2, h * 0.50, text=self.price, font=price_font, fill=SK["text"])
            note = _sk_fit_text(note_font, self.note, w - px(36))
            nw = _sk_measure(note_font, note) + px(16)
            nh = px(17)
            cy = h * 0.79
            round_rect(self, w / 2 - nw / 2, cy - nh / 2, w / 2 + nw / 2, cy + nh / 2, nh / 2,
                       fill=SK["soft2"] if sel else "#EEF3EF", outline="")
            self.create_text(w / 2, cy, text=note, font=note_font, fill=SK["deep"] if sel else SK["muted"])
        else:
            self.create_text(w / 2, h * 0.36, text=title, font=title_font,
                             fill=SK["deep"] if sel else SK["body"])
            self.create_text(w / 2, h * 0.66, text=self.price, font=price_font, fill=SK["text"])
        if sel:
            r = px(9)
            cx, cy = w - px(16), px(16)
            self.create_oval(cx - r, cy - r, cx + r, cy + r, fill=SK["green"], outline="")
            tick = sk_icon("check", px(11), "#FFFFFF")
            if tick is not None:
                self.create_image(cx, cy, image=tick)
            else:
                self.create_text(cx, cy, text="✓", fill="#FFFFFF", font=F(8, "bold"))

    def _release(self, event):
        if 0 <= event.x <= self._cw and 0 <= event.y <= self._ch and self.command:
            self.command()


class QtyStepper(tk.Canvas):
    """Pengatur jumlah  [ − 1 + ]  bersudut membulat; nilainya selalu bilangan bulat valid."""

    def __init__(self, master, value=1, minimum=1, maximum=999, width=132, height=42):
        super().__init__(master, bg=_sk_parent_bg(master, SK["white"]), highlightthickness=0, bd=0,
                         width=px(width), height=px(height), cursor="hand2")
        self.min, self.max = int(minimum), max(int(minimum), int(maximum))
        self._v = max(self.min, min(self.max, int(value)))
        self._cw, self._ch = px(width), px(height)
        self.bind("<Configure>", self._on_configure)
        self.bind("<ButtonRelease-1>", self._release)
        self._draw()

    def get(self):
        return self._v

    def set(self, value):
        try:
            value = int(value)
        except (TypeError, ValueError):
            value = self.min
        self._v = max(self.min, min(self.max, value))
        self._draw()

    def set_max(self, maximum):
        self.max = max(self.min, int(maximum))
        self.set(self._v)

    def _on_configure(self, event):
        self._cw, self._ch = max(int(event.width), 20), max(int(event.height), 20)
        self._draw()

    def _draw(self):
        self.delete("all")
        w, h = self._cw, self._ch
        round_rect(self, 1, 1, w - 1, h - 1, px(12), fill=SK["white"], outline=SK["line2"])
        for cx, name, enabled, fallback in ((w * 0.19, "minus", self._v > self.min, "−"),
                                            (w * 0.81, "plus", self._v < self.max, "+")):
            color = SK["text"] if enabled else SK["line2"]
            img = sk_icon(name, px(15), color)
            if img is not None:
                self.create_image(cx, h / 2, image=img)
            else:
                self.create_text(cx, h / 2, text=fallback, fill=color, font=F(13, "bold"))
        self.create_text(w / 2, h / 2, text=str(self._v), font=F(11, "bold"), fill=SK["text"])

    def _release(self, event):
        if not (0 <= event.x <= self._cw and 0 <= event.y <= self._ch):
            return
        if event.x < self._cw * 0.34:
            self.set(self._v - 1)
        elif event.x > self._cw * 0.66:
            self.set(self._v + 1)


class Chip(tk.Canvas):
    """Chip bulat: filter kategori dan tombol halaman. selected=True -> hijau penuh."""

    def __init__(self, master, text="", command=None, icon=None, selected=False, width=None,
                 height=40, font=None, padx=16, radius=None):
        super().__init__(master, bg=_sk_parent_bg(master, SK["bg"]), highlightthickness=0, bd=0,
                         cursor="hand2")
        self.text, self.command, self.selected = text, command, bool(selected)
        self.font = font or F(9, "bold")
        self._ch, self._hover, self._enabled = px(height), False, True
        self._isz, self._gap = px(17), px(7)
        self._icon_name = icon
        self._radius = px(radius) if radius else None
        measured = _sk_measure(self.font, text) + px(padx) * 2 + ((self._isz + self._gap) if icon else 0)
        self._cw = px(width) if width else measured
        self.configure(width=self._cw, height=self._ch)
        self.bind("<Enter>", lambda _e: self._set_hover(True))
        self.bind("<Leave>", lambda _e: self._set_hover(False))
        self.bind("<ButtonRelease-1>", self._release)
        self._draw()

    def _set_hover(self, flag):
        self._hover = flag
        self._draw()

    def set_selected(self, flag):
        if self.selected != bool(flag):
            self.selected = bool(flag)
            self._draw()

    def set_enabled(self, flag):
        self._enabled = bool(flag)
        self.configure(cursor="hand2" if flag else "arrow")
        self._draw()

    def _draw(self):
        self.delete("all")
        sel = self.selected
        if sel:
            fill, edge, fg = SK["green"], SK["green"], "#FFFFFF"
        else:
            fill = SK["soft"] if (self._hover and self._enabled) else SK["white"]
            edge, fg = SK["line2"], (SK["text"] if self._enabled else SK["line2"])
        radius = self._radius or (self._ch / 2.0 if self.text else px(12))
        round_rect(self, 1, 1, self._cw - 1, self._ch - 1, radius, fill=fill, outline=edge)
        cy = self._ch / 2.0
        icon = None
        if self._icon_name:
            icon_color = "#FFFFFF" if sel else (SK["green"] if self.text else fg)
            icon = sk_icon(self._icon_name, self._isz, icon_color)
        if self.text:
            content = _sk_measure(self.font, self.text) + ((self._isz + self._gap) if icon else 0)
            x = (self._cw - content) / 2.0
            if icon:
                self.create_image(x, cy, image=icon, anchor="w")
                x += self._isz + self._gap
            self.create_text(x, cy, text=self.text, font=self.font, fill=fg, anchor="w")
        elif icon is not None:
            self.create_image(self._cw / 2.0, cy, image=icon)

    def _release(self, event):
        if self._enabled and 0 <= event.x <= self._cw and 0 <= event.y <= self._ch and self.command:
            self.command()


class RoundSelect(tk.Canvas):
    """Pilihan dropdown bersudut membulat (pengganti Combobox bawaan)."""

    def __init__(self, master, variable, values, width=170, height=44, command=None):
        super().__init__(master, bg=_sk_parent_bg(master, SK["bg"]), highlightthickness=0, bd=0,
                         cursor="hand2")
        self.var, self.values, self.command = variable, list(values), command
        self._cw, self._ch, self._hover = px(width), px(height), False
        self.configure(width=self._cw, height=self._ch)
        self._trace = variable.trace_add("write", lambda *_: self._safe_draw())
        self.bind("<Destroy>", self._on_destroy)
        self.bind("<Configure>", self._on_configure)
        self.bind("<Enter>", lambda _e: self._set_hover(True))
        self.bind("<Leave>", lambda _e: self._set_hover(False))
        self.bind("<ButtonRelease-1>", self._popup)
        self._draw()

    def _on_destroy(self, event):
        if event.widget is self:
            try:
                self.var.trace_remove("write", self._trace)
            except (tk.TclError, ValueError):
                pass

    def _on_configure(self, event):
        self._cw, self._ch = max(int(event.width), 20), max(int(event.height), 20)
        self._draw()

    def _set_hover(self, flag):
        self._hover = flag
        self._draw()

    def _safe_draw(self):
        try:
            self._draw()
        except tk.TclError:
            pass

    def set_values(self, values):
        self.values = list(values)

    def _draw(self):
        self.delete("all")
        w, h = self._cw, self._ch
        round_rect(self, 1, 1, w - 1, h - 1, px(12), fill=SK["white"],
                   outline=SK["green"] if self._hover else SK["line2"])
        font = F(10)
        text = _sk_fit_text(font, self.var.get(), w - px(46))
        self.create_text(px(15), h / 2, text=text, font=font, fill=SK["text"], anchor="w")
        chevron = sk_icon("chevron_down", px(15), SK["muted"])
        if chevron is not None:
            self.create_image(w - px(20), h / 2, image=chevron)
        else:
            self.create_text(w - px(20), h / 2, text="▾", fill=SK["muted"], font=F(10))

    def _popup(self, event):
        if not (0 <= event.x <= self._cw and 0 <= event.y <= self._ch):
            return
        menu = tk.Menu(self, tearoff=0, bg=SK["white"], fg=SK["text"], activebackground=SK["soft"],
                       activeforeground=SK["deep"], bd=0, relief="flat", font=F(10))
        for value in self.values:
            menu.add_command(label=value, command=lambda v=value: self._choose(v))
        try:
            menu.tk_popup(self.winfo_rootx(), self.winfo_rooty() + self.winfo_height() + px(4))
        finally:
            menu.grab_release()

    def _choose(self, value):
        self.var.set(value)
        if self.command:
            self.command(value)


class RoundSearch(tk.Canvas):
    """Kolom pencarian bersudut membulat dengan ikon kaca pembesar dan teks petunjuk."""

    def __init__(self, master, variable, placeholder="Cari produk...", width=250, height=44):
        super().__init__(master, bg=_sk_parent_bg(master, SK["bg"]), highlightthickness=0, bd=0)
        self.var, self.placeholder = variable, placeholder
        self._cw, self._ch, self._focus = px(width), px(height), False
        self.configure(width=self._cw, height=self._ch)
        self.entry = tk.Entry(self, textvariable=variable, font=F(10), bd=0, relief="flat", bg=SK["white"],
                              fg=SK["text"], insertbackground=SK["green"], highlightthickness=0)
        self._entry_win = self.create_window(px(15), self._ch / 2, window=self.entry, anchor="w",
                                             width=max(20, self._cw - px(62)), height=int(self._ch * 0.6))
        self._ph = tk.Label(self, text=placeholder, font=F(10), fg=SK["muted"], bg=SK["white"], anchor="w",
                            cursor="xterm")
        self._ph_win = self.create_window(px(15), self._ch / 2, window=self._ph, anchor="w")
        self._ph.bind("<Button-1>", lambda _e: self.entry.focus_set())
        self.entry.bind("<FocusIn>", lambda _e: self._set_focus(True), add="+")
        self.entry.bind("<FocusOut>", lambda _e: self._set_focus(False), add="+")
        self._trace = variable.trace_add("write", lambda *_: self._sync_placeholder())
        self.bind("<Destroy>", self._on_destroy)
        self.bind("<Configure>", self._on_configure)
        self.bind("<Button-1>", lambda _e: self.entry.focus_set())
        self._draw()
        self._sync_placeholder()

    def _on_destroy(self, event):
        if event.widget is self:
            try:
                self.var.trace_remove("write", self._trace)
            except (tk.TclError, ValueError):
                pass

    def _on_configure(self, event):
        self._cw, self._ch = max(int(event.width), 60), max(int(event.height), 20)
        self.coords(self._entry_win, px(15), self._ch / 2)
        self.itemconfigure(self._entry_win, width=max(20, self._cw - px(62)), height=int(self._ch * 0.6))
        self.coords(self._ph_win, px(15), self._ch / 2)
        self._draw()

    def _set_focus(self, flag):
        self._focus = flag
        self._draw()

    def _sync_placeholder(self):
        try:
            self.itemconfigure(self._ph_win, state="hidden" if self.var.get() else "normal")
        except tk.TclError:
            pass

    def _draw(self):
        self.delete("bg")
        w, h = self._cw, self._ch
        round_rect(self, 1, 1, w - 1, h - 1, px(12), fill=SK["white"],
                   outline=SK["green"] if self._focus else SK["line2"], width=2 if self._focus else 1, tags="bg")
        self.tag_lower("bg")
        icon = sk_icon("search", px(18), SK["muted"])
        if icon is not None:
            self.create_image(w - px(22), h / 2, image=icon, tags="bg")
        else:
            self.create_text(w - px(22), h / 2, text="⌕", fill=SK["muted"], font=F(12), tags="bg")


class CatalogPremiumSelect(RoundSelect):
    """Dropdown katalog dengan elevation shadow tiga lapis, bukan efek hover palsu."""
    def _draw(self):
        self.delete("all")
        w, h = self._cw, self._ch
        round_rect(self, px(3), px(5), w-px(1), h-px(1), px(12),
                   fill="#D9E9DC", outline="")
        round_rect(self, px(2), px(3), w-px(2), h-px(4), px(12),
                   fill="#E8F1E9", outline="")
        round_rect(self, 1, 1, w-px(4), h-px(6), px(12),
                   fill="#FFFFFF", outline="#70B88A" if self._hover else "#D2E2D7")
        font = F(10)
        text = _sk_fit_text(font, self.var.get(), max(px(20), w-px(50)))
        self.create_text(px(15), (h-px(6))/2, text=text, font=font,
                         fill=SK["text"], anchor="w")
        chevron = sk_icon("chevron_down", px(15), SK["muted"])
        if chevron:
            self.create_image(w-px(23), (h-px(6))/2, image=chevron)
        else:
            self.create_text(w-px(23), (h-px(6))/2, text="▾", fill=SK["muted"])


class CatalogPremiumSearch(RoundSearch):
    """Kotak pencarian elevated; posisi Entry asli tidak diganti agar input tetap bekerja."""
    def _draw(self):
        self.delete("bg")
        w, h = self._cw, self._ch
        round_rect(self, px(3), px(5), w-1, h-1, px(12),
                   fill="#D9E9DC", outline="", tags="bg")
        round_rect(self, px(2), px(3), w-px(2), h-px(4), px(12),
                   fill="#E8F1E9", outline="", tags="bg")
        round_rect(self, 1, 1, w-px(4), h-px(6), px(12), fill="#FFFFFF",
                   outline=SK["green"] if self._focus else "#D2E2D7",
                   width=2 if self._focus else 1, tags="bg")
        self.tag_lower("bg")
        icon = sk_icon("search", px(18), SK["muted"])
        if icon:
            self.create_image(w-px(24), (h-px(6))/2, image=icon, tags="bg")
        else:
            self.create_text(w-px(24), (h-px(6))/2, text="⌕", fill=SK["muted"], tags="bg")


class CatalogPremiumChip(Chip):
    """Kategori katalog dengan outline dan elevation yang tampak pada resolusi biasa."""
    def _draw(self):
        self.delete("all")
        selected = self.selected
        if selected:
            fill, edge, fg = "#067C3D", "#05743A", "#FFFFFF"
        else:
            fill = "#ECF8F0" if self._hover and self._enabled else "#FFFFFF"
            edge, fg = "#CCDCD0", SK["text"] if self._enabled else SK["muted"]
        rad = self._radius or px(12)
        round_rect(self, px(2), px(4), self._cw-px(1), self._ch-1,
                   rad, fill="#DBE9DD", outline="")
        round_rect(self, 1, 1, self._cw-px(3), self._ch-px(4),
                   rad, fill=fill, outline=edge)
        cy = (self._ch-px(4))/2
        glyph = sk_icon(self._icon_name, self._isz, "#FFFFFF" if selected else SK["green"]) if self._icon_name else None
        content = _sk_measure(self.font, self.text) + ((self._isz+self._gap) if glyph else 0)
        x = (self._cw-content)/2
        if glyph:
            self.create_image(x, cy, image=glyph, anchor="w")
            x += self._isz+self._gap
        self.create_text(x, cy, text=self.text, font=self.font, fill=fg, anchor="w")


class NavButton(tk.Canvas):
    """Item menu samping: ikon + teks, latar membulat saat aktif/hover, lencana angka opsional."""

    def __init__(self, master, icon, text, command=None, height=46):
        super().__init__(master, bg=_sk_parent_bg(master, SK["white"]), highlightthickness=0, bd=0,
                         height=px(height), cursor="hand2")
        self.icon_name, self.text, self.command = icon, text, command
        self._active = self._hover = False
        self._badge = 0
        self._cw, self._ch = px(220), px(height)
        self.bind("<Configure>", self._on_configure)
        self.bind("<Enter>", lambda _e: self._set_hover(True))
        self.bind("<Leave>", lambda _e: self._set_hover(False))
        self.bind("<ButtonRelease-1>", self._release)
        self._draw()

    def _on_configure(self, event):
        self._cw, self._ch = max(int(event.width), 40), max(int(event.height), 20)
        self._draw()

    def _set_hover(self, flag):
        self._hover = flag
        self._draw()

    def set_state(self, active, hover=None):
        self._active = bool(active)
        if hover is not None:
            self._hover = bool(hover)
        self._draw()

    def set_text(self, text):
        self.text = text
        self._draw()

    def set_badge(self, count):
        self._badge = max(0, int(count))
        self._draw()

    def _draw(self):
        self.delete("all")
        w, h, active = self._cw, self._ch, self._active
        bg = SK["soft"] if active else (SK["hover"] if self._hover else SK["white"])
        if bg != SK["white"]:
            round_rect(self, 1, 1, w - 1, h - 1, px(12), fill=bg, outline=bg)
        if active:
            round_rect(self, px(4), h * 0.26, px(7), h * 0.74, px(2), fill=SK["green"], outline=SK["green"])
        color = SK["green"] if active else SK["body"]
        icon = sk_icon(self.icon_name, px(20), color)
        if icon is not None:
            self.create_image(px(30), h / 2, image=icon)
        font = F(10, "bold" if active else "normal")
        self.create_text(px(54), h / 2, text=_sk_fit_text(font, self.text, w - px(54) - px(48)), font=font,
                         fill=SK["deep"] if active else SK["text"], anchor="w")
        if self._badge:
            r = px(11)
            cx = w - px(24)
            self.create_oval(cx - r, h / 2 - r, cx + r, h / 2 + r, fill=SK["green"], outline="")
            self.create_text(cx, h / 2, text=str(self._badge) if self._badge < 100 else "99+",
                             fill="#FFFFFF", font=F(8, "bold"))

    def _release(self, event):
        if 0 <= event.x <= self._cw and 0 <= event.y <= self._ch and self.command:
            self.command()


class CatalogNavButton(NavButton):
    """Sorotan hijau solid khusus item Katalog Produk pada sidebar pelanggan."""

    def _draw(self):
        if not self._active:
            return super()._draw()
        self.delete("all")
        w, h = self._cw, self._ch
        round_rect(self, 1, 1, w - 1, h - 1, px(12),
                   fill="#067A3D" if not self._hover else "#056A36",
                   outline="#057238")
        glyph = sk_icon(self.icon_name, px(20), "#FFFFFF")
        if glyph is not None:
            self.create_image(px(30), h / 2, image=glyph)
        else:
            self.create_text(px(30), h/2, text="▦", font=F(12, "bold"), fill="white")
        font = F(10, "bold")
        self.create_text(px(54), h/2, text=_sk_fit_text(font, self.text, w-px(102)),
                         font=font, fill="#FFFFFF", anchor="w")
        if self._badge:
            cx, rr = w-px(24), px(11)
            self.create_oval(cx-rr,h/2-rr,cx+rr,h/2+rr,fill="#C6ECAC",outline="")
            self.create_text(cx,h/2,text=str(self._badge),font=F(8,"bold"),fill="#075B31")


class AccountCard(tk.Canvas):
    """Kartu akun hijau di dasar menu samping: avatar bulat, nama, keterangan, dan panah."""

    def __init__(self, master, command=None, height=66):
        super().__init__(master, bg=_sk_parent_bg(master, SK["white"]), highlightthickness=0, bd=0,
                         height=px(height), cursor="hand2")
        self.command, self._hover = command, False
        self.name, self.sub, self.avatar = "Masuk / Daftar", "", None
        self._cw, self._ch = px(220), px(height)
        self.bind("<Configure>", self._on_configure)
        self.bind("<Enter>", lambda _e: self._set_hover(True))
        self.bind("<Leave>", lambda _e: self._set_hover(False))
        self.bind("<ButtonRelease-1>", self._release)
        self._draw()

    def _on_configure(self, event):
        self._cw, self._ch = max(int(event.width), 60), max(int(event.height), 20)
        self._draw()

    def _set_hover(self, flag):
        self._hover = flag
        self._draw()

    def set_account(self, name, sub, avatar):
        self.name, self.sub, self.avatar = name, sub, avatar
        self._draw()

    def _draw(self):
        self.delete("all")
        w, h = self._cw, self._ch
        fill = SK["deep_hover"] if self._hover else SK["deep"]
        round_rect(self, 1, 1, w - 1, h - 1, px(16), fill=fill, outline=fill)
        left = px(16)
        if self.avatar is not None:
            self.create_image(left + px(20), h / 2, image=self.avatar)
        else:
            self.create_oval(left, h / 2 - px(20), left + px(40), h / 2 + px(20), fill="#FFFFFF", outline="")
        tx = left + px(40) + px(12)
        room = w - tx - px(38)
        self.create_text(tx, h / 2 - px(8), text=_sk_fit_text(F(10, "bold"), self.name, room),
                         font=F(10, "bold"), fill="#FFFFFF", anchor="w")
        self.create_text(tx, h / 2 + px(10), text=_sk_fit_text(F(8), self.sub, room), font=F(8),
                         fill="#BFE3CB", anchor="w")
        chevron = sk_icon("chevron_down", px(16), "#FFFFFF")
        if chevron is not None:
            self.create_image(w - px(22), h / 2, image=chevron)

    def _release(self, event):
        if 0 <= event.x <= self._cw and 0 <= event.y <= self._ch and self.command:
            self.command(event)


# ------------------------------------------------------------------------------
#  Opsi satuan jual (dus/karung & eceran)
# ------------------------------------------------------------------------------
_SK_UNIT_ALIAS = {"btl": "botol", "ktn": "karton", "krg": "karung", "bks": "bungkus", "gr": "g"}


def sk_unit_name(unit):
    unit = str(unit or "").strip().lower()
    return _SK_UNIT_ALIAS.get(unit, unit)


def sk_unit_title(unit):
    return unit.capitalize() if unit in ("kg", "g", "ml", "l") else unit.title()


def _sm_sale_options(product):
    """Opsi jual: kemasan (satuan stok) dan eceran bila konversi tersedia pada data.
    Harga eceran = harga kemasan / isi kemasan; faktor dipakai untuk memotong stok."""
    base_unit = sk_unit_name(product.get("satuan", "unit")) or "unit"
    try:
        pack_price = int(round(float(product.get("harga", 0) or 0)))
    except (TypeError, ValueError):
        pack_price = 0
    pack_label = ("Kardus" if base_unit in ("dus", "karton", "kardus") else
                  "Karung" if base_unit == "karung" else base_unit.title())     # label lama untuk pesanan
    pack = {"key": "pack", "label": pack_label, "title": sk_unit_title(base_unit), "unit": base_unit,
            "factor": 1.0, "price": pack_price, "pack_count": 1.0, "note": "",
            "caption": f"{sk_unit_title(base_unit)} (1 {base_unit})"}
    conv = _sm_parse_conversion(product)
    if not conv:
        return [pack]
    factor, retail_raw, _pack_token = conv
    retail_unit = sk_unit_name(retail_raw)
    retail_title = sk_unit_title(retail_unit)
    pack["note"] = f"isi {factor:g} {retail_unit}"
    retail = {"key": "each", "label": retail_title, "title": retail_title, "unit": retail_unit,
              "factor": 1.0 / factor, "price": int(round(pack_price / factor)), "pack_count": factor,
              "note": "eceran", "caption": f"{retail_title} (1 {retail_unit})"}
    return [pack, retail]


# ------------------------------------------------------------------------------
#  Katalog 2026: komponen visual TERBATAS untuk kartu produk (tanpa ubah stok/cart)
# ------------------------------------------------------------------------------
class CatalogStockBadge(PillLabel):
    """Status persediaan dengan ikon paket; hanya untuk katalog pelanggan."""
    def set_text(self, text):
        self.text = str(text)
        height = tkfont.Font(font=self.font).metrics("linespace") + px(12)
        width = _sk_measure(self.font, self.text) + px(38)
        self.configure(width=width, height=height)
        self.delete("all")
        round_rect(self, 0, 0, width, height, px(8), fill="#E4F5E8", outline="")
        glyph = sk_icon("box", px(13), "#06793A")
        if glyph is not None:
            self.create_image(px(12), height / 2, image=glyph)
        self.create_text(px(24), height / 2, text=self.text,
                         font=self.font, fill="#075B31", anchor="w")


class CatalogUnitTile(UnitTile):
    """Pilihan satuan yang lebih rapi dengan ikon keranjang dan harga tegas."""
    def _draw(self):
        self.delete("all")
        w, h, selected = self._cw, self._ch, self.selected
        fill = "#EAF7EE" if selected else ("#F6FBF7" if self._hover else "#FFFFFF")
        edge = "#078545" if selected else ("#9ED2AF" if self._hover else "#D3E4D8")
        round_rect(self, 2, 2, w - 2, h - 2, px(11), fill=fill,
                   outline=edge, width=2 if selected else 1)
        title_font, price_font, note_font = F(9), F(11, "bold"), F(8)
        title = _sk_fit_text(title_font, self.title, max(20, w - px(66)))
        cy_title = h * (0.28 if self.note else 0.36)
        glyph = sk_icon("basket", px(16), "#06793A")
        tw = _sk_measure(title_font, title)
        group_w = tw + (px(22) if glyph else 0)
        group_start = (w - group_w) / 2
        if glyph:
            self.create_image(group_start, cy_title, image=glyph, anchor="w")
        self.create_text(group_start + (px(22) if glyph else 0), cy_title,
                         text=title, font=title_font,
                         fill="#075B31" if selected else SK["body"], anchor="w")
        self.create_text(w / 2, h * (0.57 if self.note else 0.68), text=self.price,
                         font=price_font, fill="#053D25")
        if self.note:
            note = _sk_fit_text(note_font, self.note, max(20, w - px(20)))
            nw = _sk_measure(note_font, note) + px(17)
            ny = h * 0.84
            round_rect(self, w/2-nw/2, ny-px(9), w/2+nw/2, ny+px(9), px(8),
                       fill="#DCF0E1" if selected else "#F0F4F1", outline="")
            self.create_text(w/2, ny, text=note, font=note_font,
                             fill="#076537" if selected else SK["muted"])
        if selected:
            cx, cy, r = w-px(16), px(16), px(9)
            self.create_oval(cx-r, cy-r, cx+r, cy+r, fill="#078545", outline="")
            tick = sk_icon("check", px(11), "#FFFFFF")
            if tick is not None:
                self.create_image(cx, cy, image=tick)
            else:
                self.create_text(cx, cy, text="✓", font=F(8, "bold"), fill="#FFFFFF")


# ------------------------------------------------------------------------------
#  Kartu produk
# ------------------------------------------------------------------------------
def sk_build_product_card(sf, parent, p, C):
    """Satu kartu produk. Seluruh state (satuan terpilih, jumlah) dimiliki kartu ini saja,
    sehingga mengklik satuan pada satu kartu tidak pernah memengaruhi kartu lain."""
    code = p["kode"]
    stock = float(sf.store.avail_base(code))     # stok - cadangan pesanan lain + sisa eceran
    options = [o for o in _sm_sale_options(p) if o["key"] == "each" or stock >= 1 - 1e-6] or _sm_sale_options(p)
    by_key = {o["key"]: o for o in options}
    state = {"key": options[0]["key"], "hover": False}

    cell = tk.Canvas(parent, bg=C["bg"], highlightthickness=0, bd=0)
    card = tk.Frame(cell, bg=SK["white"])
    inset, radius = px(10), px(18)
    win = cell.create_window(inset, inset, window=card, anchor="nw")

    def redraw(_e=None):
        w, h = cell.winfo_width(), cell.winfo_height()
        if w < 24 or h < 24:
            return
        cell.delete("bg")
        hot = state["hover"]
        # Bayangan bertingkat nyata (terlihat pada display Windows 100% scale).
        round_rect(cell, px(6), px(9), w-px(1), h-px(1), radius,
                   fill="#D4E3D7", outline="", tags="bg")
        round_rect(cell, px(3), px(5), w-px(4), h-px(5), radius,
                   fill="#E6EFE8", outline="", tags="bg")
        round_rect(cell, 1, 1, w-px(7), h-px(9), radius,
                   fill="#FFFFFF", outline="#6AB788" if hot else "#D4E4D8",
                   width=2 if hot else 1, tags="bg")
        cell.tag_lower("bg")
        cell.itemconfigure(win, width=max(10, w - inset - px(7)),
                           height=max(10, h - inset - px(12)))

    cell.bind("<Configure>", redraw)

    body = tk.Frame(card, bg=SK["white"], padx=px(11), pady=px(11))
    body.pack(fill="both", expand=True)

    # ---- bagian atas: gambar, nama, kategori, stok, favorit
    top = tk.Frame(body, bg=SK["white"])
    top.pack(fill="x")
    size = px(98)
    visual = tk.Canvas(top, width=size, height=size, bg=SK["white"], highlightthickness=0, bd=0)
    visual.pack(side="left", padx=(0, px(12)), anchor="n")
    photo = sk_product_image(code, size, px(14), "#F7FBF7")
    round_rect(visual, 0, 0, size, size, px(14), fill="#F7FBF7", outline="#CFE2D4", width=2)
    if photo is not None:
        visual._photo = photo
        visual.create_image(0, 0, image=photo, anchor="nw")
    else:
        glyph = sk_icon(sk_category_icon(p.get("kategori")), px(44), SK["green"])
        if glyph is not None:
            visual._glyph = glyph
            visual.create_image(size / 2, size / 2, image=glyph)
        else:
            visual.create_text(size / 2, size / 2, text="SM", fill=SK["green"], font=F(16, "bold"))

    info = tk.Frame(top, bg=SK["white"])
    info.pack(side="left", fill="both", expand=True)
    name_row = tk.Frame(info, bg=SK["white"])
    name_row.pack(fill="x")
    is_fav = code in sf.favorites
    fav = IconButton(name_row, "heart_fill" if is_fav else "heart", lambda c=code: sf.toggle_favorite(c),
                     size=34, color=SK["danger"] if is_fav else SK["green"],
                     fill=SK["danger_soft"] if is_fav else SK["soft"],
                     hover=SK["danger_line"] if is_fav else SK["soft2"])
    fav.pack(side="right", anchor="n", padx=(px(6), 0))
    name_label = tk.Label(name_row, text=p.get("nama", "Produk"), font=F(12, "bold"), fg=SK["text"],
                          bg=SK["white"], justify="left", anchor="nw", wraplength=px(200))
    name_label.pack(side="left", fill="x", expand=True, anchor="n")
    name_row.bind("<Configure>", lambda e, lbl=name_label: lbl.configure(wraplength=max(px(90), e.width - px(52))))

    sub = str(p.get("kategori", "Barang"))
    if p.get("subkategori"):
        sub += f"  •  {p.get('subkategori')}"
    tk.Label(info, text=sub, font=F(9), fg=SK["muted"], bg=SK["white"], anchor="w").pack(fill="x", pady=(px(2), px(8)))
    stock_badge = CatalogStockBadge(info, "", fg=SK["deep"], fill=SK["soft"])
    stock_badge.pack(anchor="w")

    # ---- pilihan satuan
    tk.Label(body, text="Pilih satuan pembelian:", font=F(9, "bold"), fg=SK["text"], bg=SK["white"],
             anchor="w").pack(fill="x", pady=(px(13), px(7)))
    tiles_row = tk.Frame(body, bg=SK["white"])
    tiles_row.pack(fill="x")
    tiles_row.grid_columnconfigure(0, weight=1, uniform="unit")
    tiles_row.grid_columnconfigure(1, weight=1, uniform="unit")
    tiles = {}

    def current():
        return by_key.get(state["key"], options[0])

    def max_qty(opt):
        return max(1, int(stock / opt["factor"] + 1e-6)) if opt["factor"] else 1

    def stock_text(opt):
        if opt["key"] == "each":
            return f"Stok eceran: {sk_fmt_qty(int(stock * opt['pack_count'] + 1e-6))} {opt['unit']}"
        return f"Stok gudang: {sk_fmt_qty(int(stock + 1e-6))} {opt['unit']}"

    bottom = tk.Frame(body, bg=SK["white"])
    qty = QtyStepper(bottom, 1, 1, max_qty(options[0]), width=136)

    def select(key):
        if key not in by_key:
            return
        state["key"] = key
        for k, tile in tiles.items():
            tile.set_selected(k == key)
        opt = current()
        qty.set_max(max_qty(opt))
        stock_badge.set_text(stock_text(opt))

    for index, opt in enumerate(options):
        tile = CatalogUnitTile(tiles_row, opt["caption"], rupiah(opt["price"]), opt["note"],
                        selected=(index == 0), command=lambda k=opt["key"]: select(k))
        tile.grid(row=0, column=index, sticky="ew",
                  padx=(0, px(5)) if index == 0 else (px(5), 0))
        tiles[opt["key"]] = tile
    stock_badge.set_text(stock_text(options[0]))

    # ---- jumlah + tombol tambah
    bottom.pack(fill="x", side="bottom", pady=(px(14), 0))
    qty.pack(side="left")
    PillButton(bottom, "Tambah", lambda: sf.add_cart(p, qty.get(), current()), kind="primary", icon="cart",
               height=42, font=F(10, "bold"), radius=11).pack(
                   side="left", fill="x", expand=True, padx=(px(10), 0))

    def hot(flag):
        state["hover"] = flag
        redraw()

    sk_bind_hover(cell, lambda: hot(True), lambda: hot(False))
    return cell, card


# ==============================================================================
#  INTEGRASI PESANAN PELANGGAN  (pelanggan -> staf -> admin)
#
#  Alur:  Menunggu konfirmasi -> Diproses -> Siap diambil -> Selesai
#                 \-> Ditolak / Dibatalkan (voucher dikembalikan)
#
#  * Saat checkout stok BELUM dikurangi, tetapi dicadangkan: etalase hanya
#    menampilkan stok yang belum dipesan pelanggan lain.
#  * Saat staf mengonfirmasi, stok dikurangi lewat transaksi "Keluar/Penjualan"
#    (ref = nomor pesanan) sehingga FEFO/batch, riwayat, kartu stok, laporan,
#    dan peringatan stok menipis ikut ter-update otomatis.
#  * Penjualan eceran (mis. 3 pouch dari 1 dus): dus dibuka, sisanya dicatat
#    sebagai "stok eceran" (loose_stock) dan dipakai lebih dulu pada pesanan
#    eceran berikutnya.
# ==============================================================================
ST_BARU, ST_PROSES, ST_SIAP = "Menunggu konfirmasi", "Diproses", "Siap diambil"
ST_SELESAI, ST_TOLAK, ST_BATAL = "Selesai", "Ditolak", "Dibatalkan"
ADMIN_ONLY.add("batal_pesanan_pelanggan")

ORDER_STATUS_STYLE = {   # status -> (warna teks, warna latar)
    ST_BARU: ("#8A5A00", "#FFF0CC"), ST_PROSES: ("#1F6FB2", "#E3F0FA"), ST_SIAP: ("#0C5A30", "#D6ECDD"),
    ST_SELESAI: ("#41584B", "#EEF3EF"), ST_TOLAK: ("#C62828", "#FDEEEE"), ST_BATAL: ("#C62828", "#FDEEEE")}
ORDER_STATUS_INFO = {
    ST_BARU: "Pesananmu sudah diterima dan menunggu konfirmasi staf.",
    ST_PROSES: "Pesananmu dikonfirmasi dan sedang disiapkan staf.",
    ST_SIAP: "Pesananmu sudah siap. Silakan ambil di toko.",
    ST_SELESAI: "Pesanan selesai. Terima kasih sudah berbelanja di Sakinah Mart!",
    ST_TOLAK: "Maaf, pesananmu tidak dapat diproses. Voucher yang dipakai sudah dikembalikan.",
    ST_BATAL: "Pesanan dibatalkan. Voucher yang dipakai sudah dikembalikan."}


# ------------------------------------------------------------------------------
#  Store: stok eceran, cadangan, dan ketersediaan
# ------------------------------------------------------------------------------
def _loose_map(store):
    if not hasattr(store, "loose_stock") or not isinstance(store.loose_stock, dict):
        store.loose_stock = {}
    return store.loose_stock


_ord_prev_apply_data = Store.apply_data
_ord_prev_to_dict = Store.to_dict


def _ord_apply_data(self, data):
    _ord_prev_apply_data(self, data)
    loose = {}
    for key, value in (data.get("loose_stock") or {}).items():
        try:
            if float(value) > 1e-9:
                loose[str(key)] = float(value)
        except (TypeError, ValueError):
            continue
    self.loose_stock = loose


def _ord_to_dict(self):
    data = _ord_prev_to_dict(self)
    data["loose_stock"] = {k: round(float(v), 6) for k, v in _loose_map(self).items() if float(v) > 1e-9}
    return data


def _store_pack_count(self, kode):
    """Isi eceran per satuan kemasan (mis. 15 untuk '1 dus = 15 kg'); 1 bila tidak ada eceran."""
    product = self.products.get(kode)
    if not product:
        return 1.0
    options = _sm_sale_options(product)
    return float(options[1]["pack_count"]) if len(options) > 1 else 1.0


def _store_loose_of(self, kode):
    return float(_loose_map(self).get(kode, 0.0))


def _store_set_loose(self, kode, value):
    value = round(float(value), 6)
    if value > 1e-9:
        _loose_map(self)[kode] = value
    else:
        _loose_map(self).pop(kode, None)


def _store_reserved_base(self, kode, exclude_oid=None):
    """Jumlah (dalam satuan kemasan) yang dicadangkan pesanan yang masih menunggu konfirmasi."""
    total = 0.0
    for order in getattr(self, "customer_orders", []):
        if order.get("status") != ST_BARU or order.get("id") == exclude_oid:
            continue
        for item in order.get("items", []):
            if item.get("kode") == kode:
                total += float(item.get("jumlah_stok", 0) or 0)
    return total


def _store_avail_base(self, kode, exclude_oid=None):
    """Stok yang masih bisa dipesan pelanggan, dalam satuan kemasan (boleh pecahan)."""
    physical = float(self.stock_of(kode)) + self.loose_of(kode) / self.pack_count_of(kode)
    return max(0.0, physical - self.reserved_base(kode, exclude_oid))


def _store_sellable(self, kode):
    avail = self.avail_base(kode)
    return avail * self.pack_count_of(kode) >= 1 - 1e-6 if self.pack_count_of(kode) > 1 else avail >= 1 - 1e-6


Store.apply_data, Store.to_dict = _ord_apply_data, _ord_to_dict
Store.pack_count_of, Store.loose_of, Store.set_loose = _store_pack_count, _store_loose_of, _store_set_loose
Store.reserved_base, Store.avail_base, Store.sellable = _store_reserved_base, _store_avail_base, _store_sellable


# ------------------------------------------------------------------------------
#  Store: siklus pesanan
# ------------------------------------------------------------------------------
def _ord_line_mode(line):
    mode = line.get("mode")
    if mode in ("pack", "each"):
        return mode
    return "each" if float(line.get("faktor_konversi", 1) or 1) > 1.0000001 else "pack"


def _store_find_customer_order(self, oid):
    return next((o for o in getattr(self, "customer_orders", []) if o.get("id") == oid), None)


def _ord_history(order, status, who, note=""):
    order.setdefault("riwayat", []).append({"waktu": now_str(), "status": status, "oleh": who, "catatan": note})


def _ord_snapshot(self):
    return {"trx": copy.deepcopy(self.transactions), "lots": copy.deepcopy(getattr(self, "lots", None)),
            "counter": dict(self.counter), "loose": dict(_loose_map(self)),
            "orders": copy.deepcopy(getattr(self, "customer_orders", [])),
            "accounts": copy.deepcopy(getattr(self, "customer_accounts", [])), "logs": len(self.logs)}


def _ord_restore(self, snap):
    self.transactions = snap["trx"]
    if snap["lots"] is not None:
        self.lots = snap["lots"]
    self.counter = snap["counter"]
    self.loose_stock = snap["loose"]
    self.customer_orders = snap["orders"]
    self.customer_accounts = snap["accounts"]
    del self.logs[snap["logs"]:]
    self._dirty = True


def _ord_refund_vouchers(self, order):
    refunded = 0
    for account in getattr(self, "customer_accounts", []):
        for voucher in account.get("vouchers", []):
            if voucher.get("order_id") == order.get("id") and voucher.get("status") == "used":
                voucher["status"] = "available"
                voucher.pop("used_at", None)
                voucher.pop("order_id", None)
                refunded += 1
    return refunded


def _ord_plan(self, order):
    """Rencana pemotongan stok per produk: kemasan utuh, dus yang dibuka, dan sisa eceran baru."""
    agg = {}
    for item in order.get("items", []):
        entry = agg.setdefault(item["kode"], {"pack": 0, "retail": 0.0})
        if _ord_line_mode(item) == "each":
            entry["retail"] += int(item["jumlah"])
        else:
            entry["pack"] += int(item["jumlah"])
    plan = {}
    for kode, need in agg.items():
        product = self.products.get(kode)
        if not product:
            raise ValueError(f"Produk {kode} sudah tidak ada di data barang.")
        pc, loose = self.pack_count_of(kode), self.loose_of(kode)
        use_loose = min(loose, need["retail"])
        remaining = need["retail"] - use_loose
        open_packs = int(math.ceil(remaining / pc - 1e-9)) if remaining > 1e-9 else 0
        total_out = need["pack"] + open_packs
        stock = self.stock_of(kode)
        if total_out > stock:
            raise ValueError(f"Stok {product['nama']} tidak cukup: perlu {total_out} {product['satuan']}, "
                             f"tersedia {stock} {product['satuan']}.")
        plan[kode] = {"pack": need["pack"], "retail": need["retail"], "use_loose": use_loose,
                      "open_packs": open_packs, "total_out": total_out, "pc": pc,
                      "new_loose": round(loose - use_loose + open_packs * pc - remaining, 6)}
    return plan


def _store_confirm_customer_order(self, oid, user):
    """Staf mengonfirmasi pesanan: stok dikurangi (atomik; gagal = tidak ada perubahan)."""
    order = self.find_customer_order(oid)
    if not order:
        raise ValueError("Pesanan tidak ditemukan.")
    if order.get("status") != ST_BARU:
        raise ValueError(f"Pesanan ini sudah berstatus “{order.get('status')}”.")
    snap = _ord_snapshot(self)
    try:
        plan = _ord_plan(self, order)
        allocation = []
        for kode, step in plan.items():
            product, trx_ids = self.products[kode], []
            if step["total_out"] > 0:
                note = f"Pesanan pelanggan {oid}" + (" (dus dibuka untuk eceran)" if step["open_packs"] else "")
                created = self.add_transactions(
                    [{"kode": kode, "jumlah": step["total_out"], "harga": int(product.get("harga", 0))}],
                    today_iso(), "Keluar", "Penjualan", catatan=note, user=user, ref=oid, persist=False)
                trx_ids = [t["id"] for t in created]
            loose_before = self.loose_of(kode)
            self.set_loose(kode, step["new_loose"])
            allocation.append({"kode": kode, "nama": product["nama"], "satuan": product["satuan"],
                               "pack_out": step["total_out"], "open_packs": step["open_packs"],
                               "loose_used": step["use_loose"],
                               "loose_added": round(step["new_loose"] - loose_before + step["use_loose"], 6),
                               "loose_after": step["new_loose"], "trx_ids": trx_ids,
                               "satuan_eceran": next((i.get("satuan") for i in order["items"]
                                                      if i["kode"] == kode and _ord_line_mode(i) == "each"), "")})
        order["alokasi"] = allocation
        order["status"] = ST_PROSES
        order["diproses_at"], order["diproses_oleh"] = now_str(), user
        _ord_history(order, ST_PROSES, user, "Pesanan dikonfirmasi, stok dikurangi")
        self._dirty = True
        self.log_event(user, "Pesanan pelanggan dikonfirmasi", f"{oid}: stok {len(plan)} produk dikurangi")
        if not self.save():
            raise ValueError("Data gagal disimpan. Pesanan belum dikonfirmasi.")
    except Exception as exc:
        _ord_restore(self, snap)
        raise ValueError(str(exc))
    return order


def _store_advance_customer_order(self, oid, user, new_status):
    order = self.find_customer_order(oid)
    if not order:
        raise ValueError("Pesanan tidak ditemukan.")
    allowed = {ST_PROSES: ST_SIAP, ST_SIAP: ST_SELESAI}
    if allowed.get(order.get("status")) != new_status:
        raise ValueError(f"Status tidak bisa diubah dari “{order.get('status')}” ke “{new_status}”.")
    order["status"] = new_status
    _ord_history(order, new_status, user)
    if new_status == ST_SELESAI:
        order["selesai_at"] = now_str()
    self.log_event(user, "Status pesanan pelanggan", f"{oid} -> {new_status}")
    if not self.save():
        raise ValueError("Data gagal disimpan.")
    return order


def _store_reject_customer_order(self, oid, user, reason="", by_customer=False):
    """Tolak (staf) atau batalkan (pelanggan) pesanan yang BELUM dikonfirmasi; voucher dikembalikan."""
    order = self.find_customer_order(oid)
    if not order:
        raise ValueError("Pesanan tidak ditemukan.")
    if order.get("status") != ST_BARU:
        raise ValueError(f"Pesanan sudah berstatus “{order.get('status')}” dan tidak bisa {'dibatalkan' if by_customer else 'ditolak'} lagi.")
    snap = _ord_snapshot(self)
    try:
        status = ST_BATAL if by_customer else ST_TOLAK
        order["status"], order["alasan"] = status, reason
        refunded = _ord_refund_vouchers(self, order)
        _ord_history(order, status, user, reason)
        self._dirty = True
        self.log_event(user, "Pesanan pelanggan " + status.lower(),
                       f"{oid}" + (f", {refunded} voucher dikembalikan" if refunded else "") + (f" — {reason}" if reason else ""))
        if not self.save():
            raise ValueError("Data gagal disimpan.")
    except Exception as exc:
        _ord_restore(self, snap)
        raise ValueError(str(exc))
    return order


def _store_cancel_customer_order(self, oid, user, reason=""):
    """Batalkan pesanan yang stoknya sudah dikurangi: stok dikembalikan penuh, voucher dikembalikan."""
    order = self.find_customer_order(oid)
    if not order:
        raise ValueError("Pesanan tidak ditemukan.")
    if order.get("status") not in (ST_PROSES, ST_SIAP):
        raise ValueError(f"Pesanan berstatus “{order.get('status')}” tidak perlu dikembalikan stoknya.")
    snap = _ord_snapshot(self)
    try:
        for al in order.get("alokasi", []):
            kode = al["kode"]
            for trx_id in al.get("trx_ids", []):
                ok, message = self.void_transaction(trx_id, user, f"Pesanan {oid} dibatalkan")
                if not ok:
                    raise ValueError(message)
            loose = self.loose_of(kode) + float(al.get("loose_used", 0)) - float(al.get("loose_added", 0))
            if loose < -1e-9:    # sisa eceran sudah terpakai pesanan lain -> buka dus lagi
                pc = self.pack_count_of(kode)
                n = int(math.ceil(-loose / pc - 1e-9))
                product = self.products[kode]
                self.add_transactions([{"kode": kode, "jumlah": n, "harga": int(product.get("harga", 0))}],
                                      today_iso(), "Keluar", "Penjualan", user=user, ref=oid, persist=False,
                                      catatan=f"Koreksi pembatalan {oid}: dus dibuka untuk eceran")
                loose += n * pc
            self.set_loose(kode, loose)
        order["status"], order["alasan"] = ST_BATAL, reason
        _ord_refund_vouchers(self, order)
        _ord_history(order, ST_BATAL, user, reason or "Dibatalkan setelah dikonfirmasi; stok dikembalikan")
        self._dirty = True
        self.log_event(user, "Pesanan pelanggan dibatalkan", f"{oid}: stok dikembalikan" + (f" — {reason}" if reason else ""))
        if not self.save():
            raise ValueError("Data gagal disimpan.")
    except Exception as exc:
        _ord_restore(self, snap)
        self.save()
        raise ValueError(str(exc))
    return order


Store.find_customer_order = _store_find_customer_order
Store.confirm_customer_order = _store_confirm_customer_order
Store.advance_customer_order = _store_advance_customer_order
Store.reject_customer_order = _store_reject_customer_order
Store.cancel_customer_order = _store_cancel_customer_order


def _ord_pending_count(store):
    return sum(1 for o in getattr(store, "customer_orders", []) if o.get("status") == ST_BARU)


def _ord_item_text(item):
    return f"{item.get('jumlah', 0)} {item.get('satuan', '')} {item.get('nama', '')}".strip()


# ------------------------------------------------------------------------------
#  Halaman staf/admin: Pesanan pelanggan
# ------------------------------------------------------------------------------
class PesananPelangganPage(tk.Frame):
    title = "Pesanan pelanggan"
    subtitle = "Terima pesanan etalase, kurangi stok, dan serahkan ke pelanggan"
    FILTERS = ["Perlu diproses", "Diproses", "Siap diambil", "Selesai", "Ditolak/Batal", "Semua"]
    FILTER_STATUS = {"Perlu diproses": (ST_BARU,), "Diproses": (ST_PROSES,), "Siap diambil": (ST_SIAP,),
                     "Selesai": (ST_SELESAI,), "Ditolak/Batal": (ST_TOLAK, ST_BATAL)}
    STATUS_TAG = {ST_BARU: "tipis", ST_PROSES: "keluar", ST_SIAP: "masuk", ST_SELESAI: "nonaktif",
                  ST_TOLAK: "batal", ST_BATAL: "batal"}

    def __init__(self, master, app):
        super().__init__(master, bg=T.BG)
        self.app, self.store = app, app.store
        self.view_var = tk.StringVar(value="Pesanan")
        self.filter_var = tk.StringVar(value="Perlu diproses")
        self.search_var = tk.StringVar()
        self.selected = None
        pad = px(22)
        bar, row = toolbar(self)
        bar.pack(fill="x", padx=pad, pady=(px(18), px(8)))
        Segmented(row, ["Pesanan", "Stok eceran"], self.view_var, command=self._switch_view,
                  padx=12, pady=5).pack(side="left", padx=(0, px(14)))
        self.filter_seg = Segmented(row, self.FILTERS, self.filter_var, command=self.refresh, padx=10, pady=5)
        self.filter_seg.pack(side="left")
        self.search_icon = tk.Label(row, text="🔍", font=FE(11), bg=T.CARD)
        self.search_icon.pack(side="left", padx=(px(14), 0))
        self.search_entry = styled_entry(row, self.search_var, width=18)
        self.search_entry.pack(side="left", ipady=px(5), padx=(px(6), 0))
        RoundButton(row, "Segarkan", self.refresh, bg=T.PRIMARY_SOFT, fg=T.TEXT, padx=14, pady=7).pack(side="right")
        self.search_var.trace_add("write", lambda *a: self.refresh())

        self.orders_view = tk.Frame(self, bg=T.BG)
        self.orders_view.columnconfigure(0, weight=3)
        self.orders_view.columnconfigure(1, weight=2, minsize=px(430))
        self.orders_view.rowconfigure(0, weight=1)
        left = card_frame(self.orders_view)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, px(10)))
        wrap, self.tree = make_tree(left, [
            ("id", "Nomor pesanan", 150, "w"), ("waktu", "Waktu", 125, "center"), ("nama", "Pemesan", 130, "w"),
            ("item", "Item", 50, "center"), ("total", "Total", 105, "e"), ("status", "Status", 120, "center")],
            height=16)
        wrap.pack(fill="both", expand=True, padx=px(8), pady=px(8))
        self.tree.bind("<<TreeviewSelect>>", lambda e: self._on_select())
        right = card_frame(self.orders_view)
        right.grid(row=0, column=1, sticky="nsew")
        self.detail = tk.Frame(right, bg=T.CARD, padx=px(16), pady=px(14))
        self.detail.pack(fill="both", expand=True)

        self.stock_view = tk.Frame(self, bg=T.BG)
        info = card_frame(self.stock_view)
        info.pack(fill="x", pady=(0, px(8)))
        tk.Label(info, text="Stok eceran = sisa dari dus/karung yang sudah dibuka untuk penjualan eceran. "
                            "Stok kemasan di Data barang sudah dikurangi saat dus dibuka, jadi jumlah di bawah "
                            "ini adalah stok tambahan yang masih bisa dijual eceran.",
                 font=F(9), fg=T.MUTED, bg=T.CARD, justify="left", wraplength=px(1000), anchor="w").pack(
            fill="x", padx=px(16), pady=px(12))
        table = card_frame(self.stock_view)
        table.pack(fill="both", expand=True)
        wrap2, self.loose_tree = make_tree(table, [
            ("kode", "Kode", 90, "center"), ("nama", "Nama barang", 260, "w"), ("sisa", "Sisa eceran", 120, "e"),
            ("unit", "Satuan eceran", 110, "center"), ("setara", "Setara kemasan", 120, "e"),
            ("kemasan", "Stok kemasan utuh", 140, "e")], height=14)
        wrap2.pack(fill="both", expand=True, padx=px(8), pady=px(8))
        self.loose_summary = tk.Label(self.stock_view, text="", font=F(10, "bold"), fg=T.TEXT, bg=T.BG)
        self.loose_summary.pack(anchor="w", pady=(px(8), 0))
        self.orders_view.pack(fill="both", expand=True, padx=pad, pady=(0, px(16)))

    # ---------- tampilan ----------
    def _switch_view(self):
        showing_orders = self.view_var.get() == "Pesanan"
        self.orders_view.pack_forget()
        self.stock_view.pack_forget()
        for widget in (self.filter_seg, self.search_icon, self.search_entry):
            widget.pack_forget()
        if showing_orders:
            self.filter_seg.pack(side="left")
            self.search_icon.pack(side="left", padx=(px(14), 0))
            self.search_entry.pack(side="left", ipady=px(5), padx=(px(6), 0))
            self.orders_view.pack(fill="both", expand=True, padx=px(22), pady=(0, px(16)))
        else:
            self.stock_view.pack(fill="both", expand=True, padx=px(22), pady=(0, px(16)))
        self.refresh()

    def filtered(self):
        wanted = self.FILTER_STATUS.get(self.filter_var.get())
        q = self.search_var.get().strip().casefold()
        rows = []
        for order in getattr(self.store, "customer_orders", []):
            if wanted and order.get("status") not in wanted:
                continue
            if q and q not in " ".join(str(order.get(k, "")) for k in ("id", "nama", "kontak", "alamat")).casefold():
                continue
            rows.append(order)
        return list(reversed(rows))

    def refresh(self):
        if self.view_var.get() == "Pesanan":
            rows = self.filtered()
            self.tree.delete(*self.tree.get_children())
            for order in rows:
                self.tree.insert("", "end", iid=order["id"], tags=(self.STATUS_TAG.get(order.get("status"), ""),),
                                 values=(order["id"], order.get("waktu", ""), trunc(order.get("nama", ""), 22),
                                         len(order.get("items", [])), rupiah(order.get("total", 0)),
                                         order.get("status", "")))
            zebra(self.tree)
            ids = {o["id"] for o in rows}
            if self.selected not in ids:
                self.selected = rows[0]["id"] if rows else None
            if self.selected:
                try:
                    self.tree.selection_set(self.selected)
                except tk.TclError:
                    pass
            self._render_detail()
        else:
            self._refresh_loose()
        if getattr(self.app, "shell", None):
            self.app.update_alerts()

    def _refresh_loose(self):
        self.loose_tree.delete(*self.loose_tree.get_children())
        rows = []
        for kode, amount in _loose_map(self.store).items():
            product = self.store.products.get(kode)
            if product and amount > 1e-9:
                rows.append((product["nama"], kode, amount, product))
        for nama, kode, amount, product in sorted(rows):
            options = _sm_sale_options(product)
            unit = options[1]["unit"] if len(options) > 1 else product["satuan"]
            pc = self.store.pack_count_of(kode)
            self.loose_tree.insert("", "end", values=(kode, nama, sk_fmt_qty(amount), unit,
                                                      f"{amount / pc:.2f} {product['satuan']}",
                                                      f"{self.store.stock_of(kode)} {product['satuan']}"))
        zebra(self.loose_tree)
        self.loose_summary.configure(text=f"{len(rows)} produk memiliki dus yang sedang dibuka")

    def _on_select(self):
        selection = self.tree.selection()
        self.selected = selection[0] if selection else None
        self._render_detail()

    def _current(self):
        return self.store.find_customer_order(self.selected) if self.selected else None

    def _render_detail(self):
        for widget in self.detail.winfo_children():
            widget.destroy()
        order = self._current()
        if order is None:
            tk.Label(self.detail, text="Pilih pesanan di daftar untuk melihat detail.", font=F(10),
                     fg=T.MUTED, bg=T.CARD).pack(expand=True)
            return
        status = order.get("status", ST_BARU)
        fg, bg = ORDER_STATUS_STYLE.get(status, ("#41584B", "#EEF3EF"))
        head = tk.Frame(self.detail, bg=T.CARD)
        head.pack(fill="x")
        tk.Label(head, text=order["id"], font=F(12, "bold"), fg=T.TEXT, bg=T.CARD).pack(side="left")
        tk.Label(head, text=f"  {status}  ", font=F(9, "bold"), fg=fg, bg=bg).pack(side="right")
        tk.Label(self.detail, text=f"{order.get('waktu', '-')}  •  {order.get('sumber', 'Etalase pelanggan')}",
                 font=F(9), fg=T.MUTED, bg=T.CARD, anchor="w").pack(fill="x", pady=(px(2), px(8)))
        for label, value in (("Pemesan", order.get("nama")), ("Kontak", order.get("kontak")),
                             ("Alamat / lokasi", order.get("alamat")), ("Catatan", order.get("catatan"))):
            if value:
                line = tk.Frame(self.detail, bg=T.CARD)
                line.pack(fill="x", pady=px(1))
                tk.Label(line, text=label, font=F(9), fg=T.MUTED, bg=T.CARD, width=14, anchor="w").pack(side="left")
                tk.Label(line, text=str(value), font=F(9, "bold"), fg=T.TEXT, bg=T.CARD, anchor="w",
                         justify="left", wraplength=px(260)).pack(side="left", fill="x")
        wrap, tree = make_tree(self.detail, [
            ("produk", "Produk", 170, "w"), ("qty", "Jumlah", 90, "center"), ("sub", "Subtotal", 90, "e"),
            ("stok", "Stok", 120, "w")], height=6)
        wrap.pack(fill="x", pady=(px(10), px(6)))
        for item in order.get("items", []):
            note, tags = "", ()
            if status == ST_BARU:
                avail = self.store.avail_base(item["kode"], exclude_oid=order["id"])
                if _ord_line_mode(item) == "each":
                    have = int(avail * self.store.pack_count_of(item["kode"]) + 1e-6)
                else:
                    have = int(avail + 1e-9)
                note = f"tersedia {sk_fmt_qty(have)}"
                if have < int(item.get("jumlah", 0)):
                    note, tags = f"KURANG (ada {sk_fmt_qty(have)})", ("habis",)
            tree.insert("", "end", tags=tags, values=(trunc(item.get("nama", ""), 24),
                        f"{item.get('jumlah', 0)} {item.get('satuan', '')}", rupiah(item.get("subtotal", 0)), note))
        zebra(tree)
        totals = f"Subtotal {rupiah(order.get('subtotal', 0))}"
        if order.get("discount_percent"):
            totals += f"   Diskon {order['discount_percent']}% (−{rupiah(order.get('discount_amount', 0))})"
        tk.Label(self.detail, text=totals, font=F(9), fg=T.MUTED, bg=T.CARD, anchor="w").pack(fill="x")
        tk.Label(self.detail, text=f"Total bayar: {rupiah(order.get('total', 0))}", font=F(12, "bold"),
                 fg=T.PRIMARY, bg=T.CARD, anchor="w").pack(fill="x", pady=(px(2), px(6)))
        if order.get("alokasi"):
            lines = []
            for al in order["alokasi"]:
                text = f"• {al['nama']}: stok −{al['pack_out']} {al['satuan']}" if al["pack_out"] else f"• {al['nama']}: stok kemasan tetap"
                if al.get("open_packs"):
                    text += f" ({al['open_packs']} dibuka)"
                if al.get("loose_after"):
                    text += f", sisa eceran {sk_fmt_qty(al['loose_after'])} {al.get('satuan_eceran') or ''}".rstrip()
                lines.append(text)
            tk.Label(self.detail, text="Mutasi stok\n" + "\n".join(lines), font=F(8), fg=T.TEXT, bg=T.PRIMARY_SOFT,
                     justify="left", anchor="w", wraplength=px(380), padx=px(8), pady=px(6)).pack(fill="x")
        if order.get("alasan"):
            tk.Label(self.detail, text=f"Alasan: {order['alasan']}", font=F(9), fg=T.DANGER, bg=T.CARD,
                     anchor="w", wraplength=px(380), justify="left").pack(fill="x", pady=(px(4), 0))
        actions = tk.Frame(self.detail, bg=T.CARD)
        actions.pack(side="bottom", fill="x", pady=(px(10), 0))
        oid = order["id"]
        if status == ST_BARU:
            RoundButton(actions, "Konfirmasi & kurangi stok", lambda: self.confirm(oid), bg=T.PRIMARY, fg="white",
                        padx=14, pady=8).pack(side="left")
            RoundButton(actions, "Tolak", lambda: self.reject(oid), bg=T.DANGER_SOFT, fg=T.DANGER,
                        padx=14, pady=8).pack(side="left", padx=(px(8), 0))
        elif status in (ST_PROSES, ST_SIAP):
            nxt = ST_SIAP if status == ST_PROSES else ST_SELESAI
            RoundButton(actions, "Tandai siap diambil" if nxt == ST_SIAP else "Tandai selesai",
                        lambda: self.advance(oid, nxt), bg=T.PRIMARY, fg="white", padx=14, pady=8).pack(side="left")
            RoundButton(actions, "Batalkan pesanan", lambda: self.cancel(oid), bg=T.DANGER_SOFT, fg=T.DANGER,
                        padx=14, pady=8).pack(side="left", padx=(px(8), 0))

    # ---------- aksi ----------
    def _after_change(self, message, kind="success"):
        Toast.show(self, message, kind)
        self.refresh()

    def confirm(self, oid):
        try:
            self.store.confirm_customer_order(oid, self.app.user)
        except ValueError as exc:
            messagebox.showwarning("Pesanan belum bisa dikonfirmasi", str(exc), parent=self)
            self.refresh()
            return
        self._after_change("Pesanan dikonfirmasi dan stok dikurangi")

    def reject(self, oid):
        def do(reason):
            try:
                self.store.reject_customer_order(oid, self.app.user, (reason or "").strip())
            except ValueError as exc:
                messagebox.showwarning("Gagal menolak", str(exc), parent=self)
                self.refresh()
                return
            self._after_change("Pesanan ditolak")
        PromptDialog(self, "Tolak pesanan", "Pelanggan akan melihat status “Ditolak”. Voucher yang dipakai "
                     "otomatis dikembalikan.", do, ok_text="Tolak pesanan", danger=True,
                     input_label="Alasan (opsional)", height=340)

    def advance(self, oid, new_status):
        try:
            self.store.advance_customer_order(oid, self.app.user, new_status)
        except ValueError as exc:
            messagebox.showwarning("Status tidak berubah", str(exc), parent=self)
            self.refresh()
            return
        self._after_change(f"Status: {new_status}")

    def cancel(self, oid):
        if not self.app.can("batal_pesanan_pelanggan"):
            Toast.show(self, "Hanya Admin yang boleh membatalkan pesanan yang sudah dikonfirmasi", "error")
            return

        def do(reason):
            try:
                self.store.cancel_customer_order(oid, self.app.user, (reason or "").strip())
            except ValueError as exc:
                messagebox.showwarning("Gagal membatalkan", str(exc), parent=self)
                self.refresh()
                return
            self._after_change("Pesanan dibatalkan, stok dikembalikan")
        PromptDialog(self, "Batalkan pesanan", "Stok yang sudah dikurangi akan dikembalikan dan voucher "
                     "dikembalikan ke pelanggan.", do, ok_text="Batalkan pesanan", danger=True,
                     input_label="Alasan pembatalan", height=340)

    def on_show(self):
        self.refresh()


App.NAV = App.NAV[:2] + [("pesanan_pelanggan", "📥", "Pesanan pelanggan", "")] + App.NAV[2:]
App.PAGE_CLASSES["pesanan_pelanggan"] = PesananPelangganPage

_ord_prev_update_alerts = App.update_alerts


def _ord_update_alerts(self):
    _ord_prev_update_alerts(self)
    if not self.shell:
        return
    pending = _ord_pending_count(self.store)
    item = self.nav_items.get("pesanan_pelanggan")
    if item is not None:
        item.set_count(pending)
    if pending:
        try:
            self.bell.configure(text=f"🔔 {pending} pesanan baru", bg=T.WARN_SOFT, fg=T.WARN)
        except tk.TclError:
            pass


App.update_alerts = _ord_update_alerts


# ------------------------------------------------------------------------------
#  Pelanggan: Pesanan Saya (status real-time dari staf)
# ------------------------------------------------------------------------------
def sk_track_order(self):
    """Daftar pesanan milik pelanggan yang login + pencarian berdasarkan nomor pesanan."""
    win = tk.Toplevel(self.app.root)
    win.title("Pesanan Saya — Sakinah Mart")
    win.configure(bg=SK["bg"])
    win.geometry(f"{px(720)}x{px(640)}")
    win.transient(self.app.root)
    account = self._current_customer()
    head = tk.Frame(win, bg=SK["bg"], padx=px(22), pady=px(16))
    head.pack(fill="x")
    tk.Label(head, text="Pesanan Saya", font=F(19, "bold"), fg=SK["deep"], bg=SK["bg"]).pack(anchor="w")
    tk.Label(head, text="Status diperbarui oleh staf Sakinah Mart." if account else
             "Masuk untuk melihat semua pesananmu, atau cari dengan nomor pesanan.",
             font=F(9), fg=SK["body"], bg=SK["bg"]).pack(anchor="w", pady=(px(2), 0))
    search_row = tk.Frame(win, bg=SK["bg"], padx=px(22))
    search_row.pack(fill="x")
    lookup_var = tk.StringVar()
    RoundSearch(search_row, lookup_var, "Cari nomor pesanan (mis. CUS-2026...)", width=380).pack(side="left")
    holder = tk.Frame(win, bg=SK["bg"])
    holder.pack(fill="both", expand=True, padx=px(10), pady=(px(10), px(14)))
    scroller = ScrollFrame(holder, bg=SK["bg"])
    scroller.pack(fill="both", expand=True)
    body = scroller.inner

    def mine():
        username = (account or {}).get("username", "").casefold()
        orders = [o for o in getattr(self.store, "customer_orders", [])
                  if username and str(o.get("username", "")).casefold() == username]
        target = lookup_var.get().strip().casefold()
        if target:
            extra = [o for o in getattr(self.store, "customer_orders", [])
                     if target in str(o.get("id", "")).casefold() and o not in orders]
            orders = [o for o in orders if target in str(o.get("id", "")).casefold()] + extra
        return list(reversed(orders))

    def cancel(oid):
        if not messagebox.askyesno("Batalkan pesanan", "Batalkan pesanan ini? Voucher yang dipakai akan dikembalikan.",
                                   parent=win):
            return
        try:
            self.store.reject_customer_order(oid, (account or {}).get("username", "Pelanggan"),
                                             "Dibatalkan pelanggan", by_customer=True)
        except ValueError as exc:
            messagebox.showwarning("Tidak bisa dibatalkan", str(exc), parent=win)
        render()

    def render(*_):
        for widget in body.winfo_children():
            widget.destroy()
        orders = mine()
        if not orders:
            empty = tk.Frame(body, bg=SK["white"], padx=px(24), pady=px(34), highlightthickness=1,
                             highlightbackground=SK["line"])
            empty.pack(fill="x", padx=px(12), pady=px(8))
            tk.Label(empty, text="Belum ada pesanan" if not lookup_var.get().strip() else "Pesanan tidak ditemukan",
                     font=F(13, "bold"), fg=SK["text"], bg=SK["white"]).pack()
            tk.Label(empty, text="Pesanan yang kamu buat dari keranjang akan muncul di sini." if account else
                     "Periksa kembali nomor pesanan atau masuk ke akunmu.",
                     font=F(9), fg=SK["muted"], bg=SK["white"]).pack(pady=(px(4), 0))
            return
        for order in orders:
            status = order.get("status", ST_BARU)
            fg, bg = ORDER_STATUS_STYLE.get(status, (SK["body"], "#EEF3EF"))
            card = tk.Frame(body, bg=SK["white"], padx=px(18), pady=px(14), highlightthickness=1,
                            highlightbackground=SK["line"])
            card.pack(fill="x", padx=px(12), pady=px(6))
            top = tk.Frame(card, bg=SK["white"])
            top.pack(fill="x")
            tk.Label(top, text=order.get("id", ""), font=F(11, "bold"), fg=SK["text"], bg=SK["white"]).pack(side="left")
            PillLabel(top, status, fg=fg, fill=bg).pack(side="right")
            tk.Label(card, text=f"{order.get('waktu', '-')}  •  Total {rupiah(order.get('total', 0))}", font=F(9),
                     fg=SK["muted"], bg=SK["white"], anchor="w").pack(fill="x", pady=(px(2), px(6)))
            items = order.get("items", [])
            summary = "\n".join("• " + _ord_item_text(i) for i in items[:5]) + (
                f"\n… dan {len(items) - 5} item lain" if len(items) > 5 else "")
            tk.Label(card, text=summary, font=F(9), fg=SK["body"], bg=SK["white"], justify="left",
                     anchor="w").pack(fill="x")
            message = ORDER_STATUS_INFO.get(status, "")
            if order.get("alasan") and status in (ST_TOLAK, ST_BATAL):
                message += f" Alasan: {order['alasan']}."
            tk.Label(card, text=message, font=F(9, "bold"), fg=fg, bg=SK["white"], justify="left", anchor="w",
                     wraplength=px(600)).pack(fill="x", pady=(px(8), 0))
            if status == ST_BARU:
                PillButton(card, "Batalkan pesanan", lambda o=order["id"]: cancel(o), kind="danger",
                           font=F(9, "bold"), height=36, padx=16).pack(anchor="e", pady=(px(8), 0))

    lookup_var.trace_add("write", render)
    PillButton(search_row, "Segarkan", render, kind="ghost", icon=None, font=F(9, "bold"), height=44,
               padx=16).pack(side="left", padx=(px(10), 0))
    render()


CustomerStorefront.track_order = sk_track_order


# ==============================================================================
#  LAPISAN DESAIN PROFESIONAL v2  —  "Modern Corporate Retail Interface"
#  Dipasang PALING AKHIR di atas seluruh lapisan lama. Hanya mengubah tampilan:
#  Store, database JSON, autentikasi, hak akses, keranjang, checkout, poin/voucher,
#  Snack Catcher, batch FEFO/FIFO, backup/restore dan log aktivitas TIDAK diubah.
#  Komponen lama dipertahankan (nama, atribut, parameter); hanya digambar ulang.
# ==============================================================================
PRO_VERSION = "2.0"

# Token tambahan untuk sidebar gelap (aktif pada tema terang & gelap)
T.SIDEBAR_ACTIVE = "#0E5A36"
LIGHT["SIDEBAR_ACTIVE"] = "#0E5A36"
DARK["SIDEBAR_ACTIVE"] = "#1B5231"

_PRO_IMG = {}          # cache gambar terproses (dibatasi agar memori tidak membengkak)
_PRO_SRC = {"img": None}


def _pro_cache_put(key, value):
    if len(_PRO_IMG) > 24:
        _PRO_IMG.clear()
    _PRO_IMG[key] = value
    return value


def _pro_source_image():
    """Sumber foto gedung HD dari assets/branding, cache PIL."""
    if _PRO_SRC["img"] is not None:
        return _PRO_SRC["img"]
    path = branding_path("gedung_sakinah")
    if path is None:
        # Dukung lokasi foto lawas tanpa menyimpan gambar Base64 di kode.
        for name in ("foto_gedung_sakinah.jpg", "foto_gedung_sakinah.png",
                     "sakinah_mart_hero_photo.png", "sakinah_mart_hero_photo.jpg"):
            candidate = os.path.join(BASE_DIR, name)
            if os.path.isfile(candidate):
                path = candidate
                break
    if path is None:
        raise FileNotFoundError("Foto gedung belum ada di assets/branding")
    with Image.open(path) as original:
        im = original.convert("RGB")
    if im.width > 2400:
        im = im.resize((2400, round(im.height * 2400 / im.width)), Image.Resampling.LANCZOS)
    _PRO_SRC["img"] = im
    return im


def pro_rounded_photo(w, h, radius, bg):
    """Foto gedung utuh (tanpa gradasi/transparansi), sudut membulat, di-cache per ukuran."""
    w, h, radius = int(w), int(h), int(radius)
    key = ("photo", w, h, radius, bg)
    if key in _PRO_IMG:
        return _PRO_IMG[key]
    img = None
    try:
        if PIL_OK:
            from PIL import ImageOps, ImageDraw
            im = ImageOps.fit(_pro_source_image(), (w, h), Image.LANCZOS, centering=(0.5, 0.68))
            s = 3
            mask = Image.new("L", (w * s, h * s), 0)
            ImageDraw.Draw(mask).rounded_rectangle((0, 0, w * s - 1, h * s - 1), radius=radius * s, fill=255)
            mask = mask.resize((w, h), Image.LANCZOS)
            base = Image.new("RGB", (w, h), bg)
            base.paste(im, (0, 0), mask)
            img = ImageTk.PhotoImage(base)
    except Exception:
        img = None
    return _pro_cache_put(key, img)


def _pro_product_photo(code, w, h):
    """Foto produk opsional: produk_foto/<kode>.png|jpg. None bila tidak ada (placeholder dipakai)."""
    if not PIL_OK:
        return None
    key = ("prod", str(code), int(w), int(h))
    if key in _PRO_IMG:
        return _PRO_IMG[key]
    img = None
    for ext in (".png", ".jpg", ".jpeg", ".webp"):
        path = os.path.join(BASE_DIR, "produk_foto", str(code) + ext)
        if os.path.isfile(path):
            try:
                from PIL import ImageOps
                img = ImageTk.PhotoImage(ImageOps.fit(Image.open(path).convert("RGB"), (int(w), int(h)), Image.LANCZOS))
            except Exception:
                img = None
            break
    return _pro_cache_put(key, img)


# ------------------------------------------------------------------------------
#  Komponen dasar
# ------------------------------------------------------------------------------
def pro_button(parent, text, command, kind="primary", font=None, padx=18, pady=10, parent_bg=None):
    """Tombol rounded seragam. kind: primary | dark | outline | soft."""
    pbg = parent_bg or parent.cget("bg")
    styles = {
        "primary": dict(bg=T.PRIMARY, fg="#FFFFFF", outline=None),
        "dark": dict(bg=T.SIDEBAR if not STATE["dark"] else T.PRIMARY_DARK, fg="#FFFFFF", outline=None),
        "outline": dict(bg=T.CARD, fg=T.PRIMARY, outline=T.BORDER),
        "soft": dict(bg=T.PRIMARY_SOFT, fg=T.PRIMARY, outline=None),
    }[kind]
    btn = RoundButton(parent, text, command, bg=styles["bg"], fg=styles["fg"], outline=styles["outline"],
                      radius=12, font=font or F(10, "bold"), padx=padx, pady=pady, parent_bg=pbg)
    if kind == "outline":
        btn.hover_color = T.PRIMARY_SOFT
        btn.press_color = T.PRIMARY_SOFT2
    return btn


def pro_link(parent, text, command, bg, fg, hover_fg, font=None, **kw):
    lbl = tk.Label(parent, text=text, bg=bg, fg=fg, font=font or F(10, "bold"), cursor="hand2", **kw)
    lbl.bind("<Enter>", lambda e: lbl.configure(fg=hover_fg))
    lbl.bind("<Leave>", lambda e: lbl.configure(fg=fg))
    lbl.bind("<Button-1>", lambda e: command())
    return lbl


def pro_cart_icon(parent, count, command, bg):
    """Ikon keranjang vektor (konsisten, tanpa emoji) dengan lencana jumlah."""
    s = px(46)
    c = tk.Canvas(parent, width=s, height=s, bg=bg, highlightthickness=0, bd=0, cursor="hand2")
    round_rect(c, 1, 1, s - 1, s - 1, px(13), fill=T.CARD, outline=T.BORDER, tags="box")
    col = T.PRIMARY
    c.create_line(px(12), px(15), px(17), px(15), px(20), px(28), px(32), px(28), px(35), px(19), px(18), px(19),
                  fill=col, width=2, joinstyle="round", capstyle="round")
    for cx in (px(22), px(31)):
        c.create_oval(cx - px(2), px(32), cx + px(2), px(36), fill=col, outline=col)
    c.create_oval(px(28), px(2), px(44), px(18), fill=T.PRIMARY, outline=T.CARD, width=2)
    c.create_text(px(36), px(10), text=str(int(count)), fill="#FFFFFF", font=F(7, "bold"))
    c.bind("<Enter>", lambda e: c.itemconfigure("box", fill=T.PRIMARY_SOFT))
    c.bind("<Leave>", lambda e: c.itemconfigure("box", fill=T.CARD))
    c.bind("<Button-1>", lambda e: command())
    return c


def pro_icon_dot(parent, glyph, bg, soft, fg, size=40, font_size=13):
    s = px(size)
    c = tk.Canvas(parent, width=s, height=s, bg=bg, highlightthickness=0, bd=0)
    c.create_oval(1, 1, s - 1, s - 1, fill=soft, outline=soft)
    c.create_text(s / 2, s / 2, text=glyph, fill=fg, font=F(font_size, "bold"))
    return c


def pro_chip(parent, text, bg=None, fg=None, soft=None):
    bg = bg or parent.cget("bg")
    f = tk.Frame(parent, bg=soft or T.PRIMARY_SOFT, padx=px(10), pady=px(4))
    tk.Label(f, text=text, font=F(8, "bold"), fg=fg or T.PRIMARY, bg=soft or T.PRIMARY_SOFT).pack()
    return f


# ------------------------------------------------------------------------------
#  Bagian halaman publik (dipakai landing awal dan beranda area pelanggan)
# ------------------------------------------------------------------------------
def pro_hero_photo(parent, bg):
    """Kanvas foto gedung: utuh, tajam, sudut membulat, resize di-debounce + cache."""
    cv = tk.Canvas(parent, bg=bg, highlightthickness=0, bd=0, height=px(380))
    st = {"w": 0, "job": None}

    def paint():
        st["job"] = None
        try:
            w = cv.winfo_width()
            if w < px(200) or w == st["w"]:
                return
            st["w"] = w
            h = int(clamp(w / 1.28, px(300), px(520)))
            cv.configure(height=h)
            img = pro_rounded_photo(w, h, px(24), bg)
            cv.delete("all")
            if img is not None:
                cv._photo = img
                cv.create_image(0, 0, image=img, anchor="nw")
            else:
                logo = sakinah_logo("clean", px(260))
                cv._photo = logo
                if logo:
                    cv.create_image(w // 2, h // 2, image=logo)
        except tk.TclError:
            pass

    def on_cfg(_e=None):
        if st["job"]:
            try:
                cv.after_cancel(st["job"])
            except tk.TclError:
                pass
        try:
            st["job"] = cv.after(90, paint)
        except tk.TclError:
            pass

    def on_destroy(_e=None):
        if st["job"]:
            try:
                cv.after_cancel(st["job"])
            except tk.TclError:
                pass
            st["job"] = None

    cv.bind("<Configure>", on_cfg)
    cv.bind("<Destroy>", on_destroy, add="+")
    return cv


def pro_build_hero(parent, bg, on_shop, on_categories):
    hero = tk.Frame(parent, bg=bg)
    hero.grid_columnconfigure(0, weight=10, uniform="pro_hero")
    hero.grid_columnconfigure(1, weight=11, uniform="pro_hero")
    hero.grid_rowconfigure(0, weight=1)
    left = tk.Frame(hero, bg=bg)
    left.grid(row=0, column=0, sticky="w", padx=(0, px(28)))
    chip = pro_chip(left, "✦  Selamat Datang di Sakinah Mart", soft=T.PRIMARY_SOFT)
    chip.pack(anchor="w", pady=(0, px(16)))
    tk.Label(left, text="Lengkap, Murah", font=F(34, "bold"), fg=T.TEXT, bg=bg, anchor="w").pack(anchor="w")
    tk.Label(left, text="dan Bersahabat.", font=F(34, "bold"), fg=T.PRIMARY, bg=bg, anchor="w").pack(anchor="w")
    tk.Label(left, text="Temukan kebutuhan harian keluarga Anda. Pilih produk, atur jumlah, "
                        "lalu kirim pesanan dengan mudah.",
             font=F(11), fg=T.MUTED, bg=bg, justify="left", anchor="w", wraplength=px(440)).pack(
        anchor="w", pady=(px(14), px(22)))
    row = tk.Frame(left, bg=bg)
    row.pack(anchor="w")
    pro_button(row, "Belanja Sekarang   →", on_shop, "primary", font=F(11, "bold"), padx=24, pady=12).pack(side="left")
    pro_button(row, "Lihat Kategori", on_categories, "outline", font=F(11, "bold"), padx=22, pady=12).pack(
        side="left", padx=(px(12), 0))
    feats = tk.Frame(left, bg=bg)
    feats.pack(anchor="w", pady=(px(26), 0))
    for glyph, title, sub in (("▣", "Produk Lengkap", "Kebutuhan harian\nlengkap di satu tempat"),
                              ("％", "Harga Bersahabat", "Murah setiap hari"),
                              ("➜", "Belanja Mudah", "Cepat dan praktis")):
        cell = tk.Frame(feats, bg=bg)
        cell.pack(side="left", padx=(0, px(20)))
        pro_icon_dot(cell, glyph, bg, T.PRIMARY_SOFT, T.PRIMARY, size=36, font_size=11).pack(side="left")
        tx = tk.Frame(cell, bg=bg)
        tx.pack(side="left", padx=(px(8), 0))
        tk.Label(tx, text=title, font=F(9, "bold"), fg=T.TEXT, bg=bg, anchor="w").pack(anchor="w")
        tk.Label(tx, text=sub, font=F(8), fg=T.MUTED, bg=bg, anchor="w", justify="left").pack(anchor="w")
    pro_hero_photo(hero, bg).grid(row=0, column=1, sticky="ew")
    return hero


def pro_build_trust(parent, bg):
    wrap = tk.Frame(parent, bg=bg)
    card = tk.Frame(wrap, bg=T.CARD, highlightthickness=1, highlightbackground=T.BORDER)
    card.pack(padx=px(8), pady=px(4))
    items = (("✓", "Kualitas Terjamin", "Produk pilihan berkualitas"),
             ("⇄", "Pesanan Mudah", "Pilih produk, atur jumlah, kirim"),
             ("☺", "Layanan Ramah", "Tim kami siap membantu"))
    for i, (glyph, title, sub) in enumerate(items):
        cell = tk.Frame(card, bg=T.CARD, padx=px(26), pady=px(16))
        cell.pack(side="left")
        pro_icon_dot(cell, glyph, T.CARD, T.PRIMARY_SOFT, T.PRIMARY, size=40, font_size=13).pack(side="left")
        tx = tk.Frame(cell, bg=T.CARD)
        tx.pack(side="left", padx=(px(12), 0))
        tk.Label(tx, text=title, font=F(10, "bold"), fg=T.PRIMARY, bg=T.CARD, anchor="w").pack(anchor="w")
        tk.Label(tx, text=sub, font=F(8), fg=T.MUTED, bg=T.CARD, anchor="w").pack(anchor="w")
        if i < len(items) - 1:
            tk.Frame(card, bg=T.BORDER, width=1).pack(side="left", fill="y", pady=px(14))
    return wrap


PRO_CAT_GLYPH = {"Buah": "❀", "Sabun/Detergen": "✧", "Food": "◒", "Non Food": "▣", "Sembako": "▥"}


def pro_build_categories(parent, bg, categories, on_pick, on_all):
    sec = tk.Frame(parent, bg=bg)
    head = tk.Frame(sec, bg=bg)
    head.pack(fill="x", padx=px(8))
    tk.Label(head, text="✦  KATEGORI", font=F(8, "bold"), fg=T.ACCENT, bg=bg).pack(anchor="w")
    tk.Label(head, text="Kategori Produk", font=F(18, "bold"), fg=T.TEXT, bg=bg).pack(anchor="w", pady=(px(2), 0))
    tk.Label(head, text="Berbagai kebutuhan harian tersedia lengkap untuk Anda.", font=F(9),
             fg=T.MUTED, bg=bg).pack(anchor="w", pady=(px(2), px(14)))
    grid = tk.Frame(sec, bg=bg)
    grid.pack(fill="x", padx=px(8))
    cats = list(categories)[:8]
    for i, name in enumerate(cats):
        grid.grid_columnconfigure(i, weight=1, uniform="pro_cat")
        card = tk.Frame(grid, bg=T.CARD, highlightthickness=1, highlightbackground=T.BORDER, cursor="hand2",
                        padx=px(10), pady=px(14))
        card.grid(row=0, column=i, sticky="nsew", padx=px(5))
        dot = pro_icon_dot(card, PRO_CAT_GLYPH.get(name, "◇"), T.CARD, T.PRIMARY_SOFT, T.PRIMARY, size=38, font_size=13)
        dot.pack()
        lbl = tk.Label(card, text=name, font=F(9, "bold"), fg=T.TEXT, bg=T.CARD, cursor="hand2", wraplength=px(120))
        lbl.pack(pady=(px(8), 0))

        def over(_e, c=card, d=dot, l=lbl):
            c.configure(bg=T.PRIMARY_SOFT, highlightbackground=T.PRIMARY)
            d.configure(bg=T.PRIMARY_SOFT)
            l.configure(bg=T.PRIMARY_SOFT)

        def out(_e, c=card, d=dot, l=lbl):
            c.configure(bg=T.CARD, highlightbackground=T.BORDER)
            d.configure(bg=T.CARD)
            l.configure(bg=T.CARD)

        for w in (card, dot, lbl):
            w.bind("<Enter>", over)
            w.bind("<Leave>", out)
            w.bind("<Button-1>", lambda _e, n=name: on_pick(n))
    pro_button(sec, "Lihat Semua Kategori   →", on_all, "primary", font=F(9, "bold"), padx=20, pady=9,
               parent_bg=bg).pack(pady=(px(16), 0))
    return sec


def pro_storefront_home(owner, parent, C):
    """Beranda di dalam area pelanggan: hero, keunggulan, kategori (menggantikan hero lama)."""
    bg = C["bg"]

    def pick(name):
        owner.category.set(name)
        owner.show_catalog()

    def all_cats():
        owner.category.set("Semua kategori")
        owner.show_catalog()

    hero_wrap = tk.Frame(parent, bg=bg)
    hero_wrap.pack(fill="x", padx=px(12), pady=(0, px(14)))
    pro_build_hero(hero_wrap, bg, owner.show_catalog, all_cats).pack(fill="x")
    pro_build_trust(parent, bg).pack(fill="x", pady=(px(4), px(16)))
    pro_build_categories(parent, bg, owner.store.categories(), pick, all_cats).pack(fill="x", pady=(0, px(16)))


# ------------------------------------------------------------------------------
#  Landing page publik (halaman awal aplikasi)
# ------------------------------------------------------------------------------
# ============================================================================
# BERANDA PREMIUM — hanya untuk halaman awal publik.
# Komponen login, dashboard, katalog, pelanggan dan bisnis tidak diubah.
# Foto gedung & logo selalu dibaca dari assets/branding menggunakan Pillow.
# ============================================================================

class SakinahPremiumLanding(tk.Canvas):
    """Hero premium responsif, semua tombol canvas aktif dan foto tetap eksternal."""

    def __init__(self, parent, on_shop, on_categories, bg="#F9FCF9"):
        super().__init__(parent, bg=bg, highlightthickness=0, bd=0,
                         height=px(680), cursor="arrow")
        self._shop = on_shop
        self._cats = on_categories
        self._bg = bg
        self._images = {}
        self._pending = None
        self._last_width = 0
        self.bind("<Configure>", self._resize)
        self.bind("<Destroy>", self._cleanup, add="+")

    def _cleanup(self, _event):
        if self._pending:
            try: self.after_cancel(self._pending)
            except tk.TclError: pass
            self._pending = None

    def _resize(self, event):
        if abs(event.width - self._last_width) < px(3):
            return
        if self._pending:
            try: self.after_cancel(self._pending)
            except tk.TclError: pass
        self._pending = self.after(70, self._paint)

    def _image_photo(self, w, h):
        """Border putih, bayangan lembut dan foto tajam tanpa fade/transparansi."""
        key = (w, h)
        if self._images.get("photo_key") == key:
            return self._images.get("photo")
        if not PIL_OK:
            return None
        try:
            from PIL import ImageOps, ImageDraw, ImageFilter
            src = _pro_source_image()  # assets/branding/gedung_sakinah.*
            im = ImageOps.fit(src, (w-20, h-20), Image.Resampling.LANCZOS,
                              centering=(0.5, 0.60)).convert("RGBA")
            alpha = Image.new("L", im.size, 0)
            ImageDraw.Draw(alpha).rounded_rectangle((0, 0, im.width-1, im.height-1),
                                                   radius=px(32), fill=255)
            im.putalpha(alpha)
            surface = Image.new("RGBA", (w, h), (0,0,0,0))
            sh = Image.new("RGBA", (w,h), (0,0,0,0))
            ImageDraw.Draw(sh).rounded_rectangle((px(11),px(15),w-px(7),h-px(3)),
                                                   radius=px(34), fill=(25,83,48,70))
            sh = sh.filter(ImageFilter.GaussianBlur(px(10)))
            surface.alpha_composite(sh)
            ImageDraw.Draw(surface).rounded_rectangle((0,0,w-px(2),h-px(10)),
                                                        radius=px(38),fill="white")
            surface.alpha_composite(im, (px(10),px(9)))
            photo = ImageTk.PhotoImage(surface)
            self._images.update({"photo_key":key, "photo":photo})
            return photo
        except (OSError, ValueError, tk.TclError) as error:
            print(f"[Beranda] Foto gedung belum dimuat: {error}", file=sys.stderr)
            return None

    def _text(self, x, y, value, size, weight="normal", color="#153D2B", anchor="nw", **kw):
        return self.create_text(x,y,text=value,font=F(size,weight),fill=color,
                                anchor=anchor,**kw)

    def _action(self, tag, callback):
        self.tag_bind(tag, "<Button-1>", lambda _e: callback())
        self.tag_bind(tag, "<Enter>", lambda _e: self.configure(cursor="hand2"))
        self.tag_bind(tag, "<Leave>", lambda _e: self.configure(cursor="arrow"))

    def _button(self, x, y, w, h, name, action, filled=True, icon=""):
        tag = "landing_btn_" + ("shop" if filled else "cats")
        color = "#087A3D" if filled else "#FFFFFF"
        border = "#087A3D" if not filled else "#087A3D"
        round_rect(self, x,y,x+w,y+h,px(12),fill=color,outline=border,width=1,tags=tag)
        content = (icon + "   " if icon else "") + name
        self._text(x+w/2,y+h/2,content,11,"bold", "white" if filled else "#087A3D",
                   anchor="center",tags=tag)
        self._action(tag, action)

    def _backdrop(self, w, h):
        # Latar gradasi sangat lembut: dekorasi vektor, bukan foto Base64.
        if PIL_OK:
            try:
                from PIL import Image
                base = Image.new("RGB",(1,h))
                p=base.load()
                for j in range(h):
                    k=j/max(1,h-1)
                    p[0,j]=(int(249-5*k),int(253-3*k),int(250-5*k))
                base=base.resize((w,h))
                grad=ImageTk.PhotoImage(base)
                self._images["gradient"] = grad
                self.create_image(0,0,anchor="nw",image=grad)
            except Exception:
                self.configure(bg="#F5FAF5")
        # Ornamen organik hanya di tepi, menjaga ruang putih tetap lega.
        self.create_polygon(0,h-px(120),px(160),h-px(28),px(410),h,
                            0,h,fill="#DDEEDC",outline="",smooth=True)
        self.create_polygon(0,h-px(78),px(160),h-px(13),px(340),h,
                            0,h,fill="#0D713B",outline="",smooth=True)
        self.create_line(0,h-px(87),px(120),h-px(32),px(350),h,
                         fill="#D7AA27",width=px(2),smooth=True)
        self.create_polygon(w-px(175),h, w-px(110),h-px(38),w,h-px(62),w,h,
                            fill="#E0F0DF",outline="",smooth=True)
        self.create_polygon(0,0,px(190),0,0,px(45),fill="#E7F4E9",outline="",smooth=True)

    def _feature(self, x, y, icon, heading, detail, compact=False):
        r=px(21) if not compact else px(18)
        self.create_oval(x,y,x+2*r,y+2*r,fill="#E4F3E6",outline="")
        self._text(x+r,y+r,icon,15 if not compact else 12,"bold","#087A3D",anchor="center")
        self._text(x+2*r+px(12),y+px(1),heading,10,"bold","#163D2C")
        self._text(x+2*r+px(12),y+px(23),detail,8,"normal","#667886")

    def _trust(self, x, y, width, compact=False):
        h=px(86) if not compact else px(154)
        # Bayangan tipis berupa dua lapisan rounded, tanpa efek AI yang berlebihan.
        round_rect(self,x+px(2),y+px(5),x+width+px(2),y+h+px(5),px(21),
                   fill="#E3EBE5",outline="")
        round_rect(self,x,y,x+width,y+h,px(20),fill="#FFFFFF",outline="#E8F0E9",width=1)
        if compact:
            slots=[(px(20),px(18)),(width/2,px(18)),(px(20),px(88)),(width/2,px(88))]
        else:
            slots=[(px(24)+i*width/4,px(22)) for i in range(4)]
            for i in range(1,4):
                xx=x+i*width/4
                self.create_line(xx,y+px(18),xx,y+h-px(18),fill="#DDE8DE",width=1)
        for (icon,label,desc),(dx,dy) in zip([
            ("✓","Kualitas Terjamin","Produk pilihan berkualitas"),
            ("➜","Pesanan Mudah","Pilih produk, atur jumlah, kirim"),
            ("♧","Layanan Ramah","Tim kami siap membantu")], slots):
            self._feature(x+dx,y+dy,icon,label,desc,compact=True)
        dx,dy=slots[3]
        ix=x+dx
        iy=y+dy
        self.create_oval(ix,iy,ix+px(38),iy+px(38),fill="#F4E9F4",outline="")
        self._text(ix+px(19),iy+px(19),"◎",23,"bold","#BC3D93",anchor="center")
        self._text(ix+px(48),iy-px(2),"Ikuti Kami di Instagram",9,"bold","#153D2B")
        for j,(handle,username) in enumerate((("@alifathonii","alifathonii"),
                                                ("@auliaadyllc","auliaadyllc"))):
            # Tautan aktif ke Instagram, bukan teks dekoratif.
            tx=ix+px(49)+j*px(120)
            yy=iy+px(23)
            tag="instagram_"+username
            round_rect(self,tx,yy,tx+px(113),yy+px(26),px(13),
                       fill="#FFFFFF",outline="#16833C",tags=tag)
            self._text(tx+px(56),yy+px(13),handle,8,"bold","#125D32",anchor="center",tags=tag)
            self._action(tag,lambda u=username: __import__("webbrowser").open(
                "https://www.instagram.com/"+u+"/"))

    def _paint(self):
        self._pending = None
        if not self.winfo_exists():
            return
        w=self.winfo_width()
        if w<px(360):
            return
        self._last_width=w
        self.delete("all")
        compact=w<px(1440)
        # Saat jendela sempit, foto dipindah ke bawah teks, bukan dipotong.
        height=px(1050) if compact else px(710)
        self.configure(height=height)
        self._backdrop(w,height)
        left=px(48)
        if compact:
            photo_x=left
            photo_y=px(465)
            photo_w=w-2*left
            photo_h=px(315)
            trust_y=px(825)
        else:
            photo_x=int(w*.452)
            photo_y=px(42)
            photo_w=w-photo_x-px(35)
            photo_h=min(px(525),int(photo_w*.64))
            trust_y=max(px(575),photo_y+photo_h+px(24))
        # Tekstual hero kiri, tanpa mengubah kata dari desain referensi.
        cy=px(85) if not compact else px(52)
        round_rect(self,left,cy,left+px(305),cy+px(35),px(18),
                   fill="#E5F3E8",outline="")
        self._text(left+px(17),cy+px(17),"✦  Selamat Datang di Sakinah Mart",10,"bold","#145630",anchor="w")
        titley=cy+px(57)
        self._text(left,titley,"Lengkap, Murah",35,"bold","#103D2B")
        self._text(left,titley+px(64),"dan Bersahabat.",35,"bold","#078138")
        self.create_line(left+px(205),titley+px(126),left+px(350),titley+px(119),
                         left+px(460),titley+px(129),fill="#5BAE25",width=px(4),
                         smooth=True,capstyle="round")
        self._text(left,titley+px(152),
            "Temukan kebutuhan harian keluarga Anda. Pilih produk,\n"
            "atur jumlah, lalu kirim pesanan dengan mudah.",
            11,color="#647388")
        by=titley+px(229)
        self._button(left,by,px(244),px(53),"Belanja Sekarang  →",self._shop,True,icon="▣")
        self._button(left+px(263),by,px(204),px(53),"Lihat Kategori",self._cats,False,icon="▦")
        fy=by+px(91)
        if compact:
            for i,(icon,label,desc) in enumerate((("▣","Produk Lengkap","Kebutuhan harian"),
                                                 ("%","Harga Bersahabat","Murah setiap hari"),
                                                 ("➜","Belanja Mudah","Cepat dan praktis"))):
                self._feature(left+i*(w-2*left)/3,fy,icon,label,desc,compact=True)
        else:
            for i,(icon,label,desc) in enumerate((("▣","Produk Lengkap","Kebutuhan harian"),
                                                 ("%","Harga Bersahabat","Murah setiap hari"),
                                                 ("➜","Belanja Mudah","Cepat dan praktis"))):
                self._feature(left+i*px(201),fy,icon,label,desc,compact=True)
        # Foto asli Pillow (bukan disimpan sebagai kode), border putih & shadow.
        image=self._image_photo(photo_w,photo_h)
        if image is not None:
            self.create_image(photo_x,photo_y,anchor="nw",image=image)
        else:
            round_rect(self,photo_x,photo_y,photo_x+photo_w,photo_y+photo_h,
                       px(32),fill="#E4F2EA",outline="white",width=px(8))
            self._text(photo_x+photo_w/2,photo_y+photo_h/2,
                       "Foto gedung: assets/branding/gedung_sakinah",12,
                       color="#36694B",anchor="center")
        # Penegasan hijau hanya di sisi bawah foto.
        if not compact:
            self.create_arc(photo_x+photo_w-px(120),photo_y+photo_h-px(30),
                            photo_x+photo_w+px(6),photo_y+photo_h+px(6),
                            style="arc",start=205,extent=120,outline="#7EBF45",width=px(4))
        trust_x=px(105) if not compact else left
        trust_w=w-2*trust_x
        self._trust(trust_x,trust_y,trust_w,compact=compact)


def pro_build_premium_landing(parent, on_shop, on_categories):
    """Tampilan yang hanya dipakai beranda publik, bukan halaman pelanggan lainnya."""
    return SakinahPremiumLanding(parent,on_shop,on_categories)



# ============================================================================
# Halaman TENTANG KAMI — desktop premium, foto transparan berasal dari file PNG.
# Hanya mengganti alur menu Tentang Kami pada landing page publik.
# ============================================================================
class SakinahAboutCanvas(tk.Canvas):
    """Desain editorial responsif; foto tokoh tidak pernah di-embed ke Python."""
    def __init__(self, master):
        super().__init__(master, bg="#F6FAF6", bd=0, highlightthickness=0)
        self._photos = []
        self._photo_cache = {}
        self._render_after = None
        self.bind("<Configure>", self._schedule_render)

    def _schedule_render(self, _event=None):
        if self._render_after is not None:
            self.after_cancel(self._render_after)
        self._render_after = self.after(60, self.render)

    def _person_image(self, stem, width, height):
        """Baca foto PNG eksternal; crop setengah badan, jaga aspek dan transparansi."""
        key = (stem, width, height)
        if key in self._photo_cache:
            return self._photo_cache[key]
        path = branding_path(stem)
        if not (PIL_OK and path):
            self._photo_cache[key] = None
            return None
        try:
            with Image.open(path) as original:
                im = original.convert("RGBA")
                # Koordinat relatif ke foto asli yang disediakan pengembang.
                # Aulia: crop rambut hingga pinggang, bukan seluruh tubuh.
                # Ali: crop rambut hingga pinggang sehingga framing setara.
                if stem == "aulia_adylla":
                    area = (.340, .405, .675, .795)
                else:
                    area = (0.0, 0.0, 1.0, .570)
                x1 = int(im.width * area[0]); y1 = int(im.height * area[1])
                x2 = int(im.width * area[2]); y2 = int(im.height * area[3])
                im = im.crop((x1, y1, x2, y2))
                alpha = im.getchannel("A").getbbox()
                if alpha:
                    im = im.crop(alpha)
                factor = min(width / im.width, height / im.height)
                resized = im.resize((max(1, round(im.width * factor)),
                                     max(1, round(im.height * factor))),
                                    Image.Resampling.LANCZOS)
                result = ImageTk.PhotoImage(resized)
                self._photo_cache[key] = result
                return result
        except (OSError, ValueError, tk.TclError) as exc:
            print("[Tentang Kami] Foto gagal dibaca:", exc, file=sys.stderr)
            self._photo_cache[key] = None
            return None

    def render(self):
        self._render_after = None
        if not self.winfo_exists():
            return
        w = self.winfo_width()
        if w < 200:
            return
        self.delete("all")
        self._photos = []
        scale = min(1.28, max(.58, w / 1600.0))
        h = int(740 * scale)
        self.configure(height=h)
        def pos(v): return round(v * scale)
        def rr(x1,y1,x2,y2,r,fill,outline="",width=1,tags=()):
            return round_rect(self,pos(x1),pos(y1),pos(x2),pos(y2),pos(r),
                              fill=fill,outline=outline,width=width,tags=tags)
        def label(x,y,text,size,color,weight="normal",anchor="center",font=None,tags=()):
            return self.create_text(pos(x),pos(y),text=text,anchor=anchor,fill=color,
                 font=(font or T.FONT,max(8,round(size*scale)),weight),tags=tags)
        def fitted_line(x, y, text, max_width, size, color, weight="normal"):
            # Fit otomatis berdasarkan ukuran font Tk pada layar aktual.
            font_size=max(8,round(size*scale))
            while font_size > 8 and tkfont.Font(family=T.FONT,size=font_size,weight=weight).measure(text) > pos(max_width):
                font_size -= 1
            return self.create_text(pos(x),pos(y),text=text,anchor="center",fill=color,
                                    font=(T.FONT,font_size,weight))
        green="#06482D"; mid="#087C45"; muted="#657669"; accent="#B4C64F"
        self.create_rectangle(0,0,w,h,fill="#F6FAF6",outline="")
        self.create_oval(pos(-210),pos(-270),pos(410),pos(320),fill="#E7F3E9",outline="")
        self.create_oval(pos(1330),pos(-230),pos(1870),pos(240),fill="#ECF5EE",outline="")
        self.create_polygon(0,pos(655),pos(300),pos(690),pos(610),pos(700),pos(920),pos(682),
                            pos(1290),pos(702),w,pos(635),w,h,0,h,
                            smooth=True,fill="#DDEDE0",outline="")
        self.create_polygon(0,pos(709),pos(400),pos(728),pos(850),pos(710),pos(1200),pos(736),w,pos(705),w,h,0,h,
                            smooth=True,fill="#BBD8BF",outline="")
        # Judul halaman / editorial hero, visual selaras halaman sebelumnya.
        label(800,77,"SAKINAH  MART",13,mid,"bold")
        self.create_line(pos(560),pos(78),pos(686),pos(78),fill="#BDD4C4",width=2)
        self.create_line(pos(914),pos(78),pos(1040),pos(78),fill="#BDD4C4",width=2)
        label(800,158,"Tentang Kami",48,green,"bold")
        self.create_line(pos(735),pos(205),pos(865),pos(205),fill=accent,width=max(3,pos(4)),capstyle="round")
        fitted_line(800,246,"Dibangun untuk pengelolaan minimarket yang lebih baik.",625,15,muted)
        # Kartu putih dibuat sedikit lebih tinggi dan tulisan dijaga tak melampaui bingkai.
        rr(486,302,1118,617,28,"#E4EDE6")
        rr(481,296,1113,610,28,"#FFFFFF",outline="#DEEADF")
        rr(652,318,947,363,20,"#E4F1CD")
        label(800,340,"MENGENAL KAMI",15,green,"bold")
        for idx, line in enumerate((
            "Kami adalah dua orang Industrial",
            "Engineer yang mencoba untuk",
            "mengoptimalkan sebuah sistem",
            "pencatatan dalam Sakinah Mart",
        )):
            fitted_line(797,408+idx*33,line,570,19,"#253D30")
        self.create_line(pos(657),pos(541),pos(940),pos(541),fill="#D8E7DC",width=2)
        fitted_line(797,573,"Berfokus pada solusi yang rapi, efisien, dan mudah digunakan.",568,13,mid,"bold")
        # Ali di kiri, Aulia di kanan; kedua foto memakai crop setengah badan.
        for stem,name,npm,ig,x in (("ali_fathoni","Ali Fathoni","25-003","@alifathonii",56),
                                    ("aulia_adylla","Aulia Adylla","25-013","@auliaadyllc",1208)):
            rr(x+17,170,x+333,614,30,"#D5E7D8")
            rr(x+12,164,x+328,606,30,"#0A5635",outline="#AFCFAD",width=2)
            self.create_oval(pos(x+46),pos(200),pos(x+294),pos(515),fill="#146D43",outline="")
            photo = self._person_image(stem,pos(310),pos(383))
            if photo is not None:
                self._photos.append(photo)
                self.create_image(pos(x+170),pos(566),image=photo,anchor="s")
            else:
                label(x+170,386,"Foto: assets/branding/"+stem+".png",10,"#FFFFFF")
            rr(x-1,571,x+344,683,22,"#DFEAE1")
            rr(x-6,566,x+338,675,22,"#063D29",outline="#709C74",width=2)
            fitted_line(x+166,597,name,310,23,"#FFFFFF","bold")
            label(x+166,627,"NPM  "+npm,12,"#D2E7D2","bold")
            label(x+166,651,ig,12,"#C8DFA4","bold",tags=("insta_"+stem,))
            self.tag_bind("insta_"+stem,"<Button-1>",lambda e,u=ig[1:]: __import__("webbrowser").open("https://www.instagram.com/"+u+"/"))
            self.tag_bind("insta_"+stem,"<Enter>",lambda e:self.configure(cursor="hand2"))
            self.tag_bind("insta_"+stem,"<Leave>",lambda e:self.configure(cursor=""))
        label(800,664,"DIBUAT DENGAN KOLABORASI DAN DEDIKASI",10,"#768E7D","bold")


def pro_show_about_page(self):
    """Halaman navigasi penuh yang menggantikan pop-up lama pada Tentang Kami."""
    self.clear_root()
    apply_palette(False)
    bg = "#F6FAF6"
    page = tk.Frame(self.root, bg=bg)
    page.pack(fill="both",expand=True)
    header = tk.Frame(page,bg="#FFFFFF")
    header.pack(fill="x")
    hin = tk.Frame(header,bg="#FFFFFF")
    hin.pack(fill="x",padx=px(36),pady=px(10))
    hin.grid_columnconfigure(1,weight=1)
    logo = sakinah_logo("clean",px(150))
    brand = tk.Label(hin,image=logo,bg="#FFFFFF",cursor="hand2") if logo else tk.Label(
        hin,text="Sakinah Mart",fg=T.PRIMARY,bg="#FFFFFF",font=F(17,"bold"),cursor="hand2")
    brand._logo = logo
    brand.grid(row=0,column=0,sticky="w")
    brand.bind("<Button-1>",lambda e:self.show_login())
    nav=tk.Frame(hin,bg="#FFFFFF")
    nav.grid(row=0,column=1)
    def go_catalog(category=None):
        self.show_customer_home()
        ch=getattr(self,"customer_home",None)
        if ch is not None:
            if category:
                ch.category.set(category)
            ch.show_catalog()
    def account():
        self.show_customer_home()
        ch=getattr(self,"customer_home",None)
        if ch is not None: ch.open_customer_account()
    def cart():
        self.show_customer_home()
        ch=getattr(self,"customer_home",None)
        if ch is not None: ch.show_cart()
    for text,command in (("Beranda",self.show_login),("Produk",go_catalog),
                         ("Kategori",lambda:go_catalog()),("Tentang Kami",lambda:None),
                         ("Kontak",lambda:__import__("webbrowser").open("https://www.instagram.com/alifathonii/"))):
        col=tk.Frame(nav,bg="#FFFFFF")
        col.pack(side="left",padx=px(15))
        active=text=="Tentang Kami"
        pro_link(col,text,command,"#FFFFFF",T.PRIMARY if active else T.TEXT,T.PRIMARY,F(10,"bold")).pack()
        tk.Frame(col,bg=T.PRIMARY if active else "#FFFFFF",height=2,width=px(38)).pack(pady=(px(3),0))
    right=tk.Frame(hin,bg="#FFFFFF")
    right.grid(row=0,column=2,sticky="e")
    pro_cart_icon(right,0,cart,"#FFFFFF").pack(side="left",padx=(0,px(10)))
    pro_button(right,"Login Pengelola  →",self.show_staff_login,"dark",font=F(9,"bold"),
               padx=16,pady=10,parent_bg="#FFFFFF").pack(side="left",padx=(0,px(10)))
    pro_button(right,"Akun / Daftar",account,"outline",font=F(9,"bold"),
               padx=16,pady=10,parent_bg="#FFFFFF").pack(side="left")
    tk.Frame(page,bg="#E5ECE6",height=1).pack(fill="x")
    # Scroll agar identitas tidak terpotong pada resolusi yang lebih pendek.
    sc=ScrollFrame(page,bg=bg)
    sc.pack(fill="both",expand=True)
    canvas=SakinahAboutCanvas(sc.inner)
    canvas.pack(fill="x")
    canvas.bind("<Configure>", lambda e: canvas._schedule_render(),add="+")
    tk.Label(sc.inner,text="© Sakinah Mart  •  @alifathonii  •  @auliaadyllc",
             bg=bg,fg="#647A6D",font=F(9)).pack(pady=(px(8),px(20)))
    self._about_page_canvas=canvas


def pro_show_landing(self):
    self.clear_root()
    apply_palette(False)
    bg = T.BG
    page = tk.Frame(self.root, bg=bg)
    page.pack(fill="both", expand=True)

    def storefront():
        ch = getattr(self, "customer_home", None)
        try:
            return ch if ch is not None and ch.winfo_exists() else None
        except tk.TclError:
            return None

    def cart_count():
        ch = storefront()
        return sum(int(v) for v in ch.cart.values()) if ch is not None else 0

    def enter_catalog(category=None):
        self.show_customer_home()
        ch = storefront()
        if ch is not None:
            if category:
                ch.category.set(category)
            ch.show_catalog()

    def open_account():
        self.show_customer_home()
        ch = storefront()
        if ch is not None:
            ch.open_customer_account()

    def open_cart():
        self.show_customer_home()
        ch = storefront()
        if ch is not None:
            ch.show_cart()

    def about():
        # Navigasi halaman Tentang Kami, bukan messagebox.
        self.show_about_page()

    def contact():
        messagebox.showinfo("Kontak",
                            "Ikuti kami di Instagram:\n@alifathonii\n@auliaadyllc\n\n"
                            "Atau kunjungi langsung Sakinah Mart.", parent=self.root)

    scroll = ScrollFrame(page, bg=bg)
    inner = scroll.inner
    cat_anchor = {"w": None}

    def goto_categories():
        w = cat_anchor["w"]
        if w is None:
            return
        try:
            inner.update_idletasks()
            total = max(1, inner.winfo_height())
            offset = w.winfo_rooty() - inner.winfo_rooty()
            scroll.canvas.yview_moveto(clamp(offset / float(total), 0, 1))
        except tk.TclError:
            pass

    # ---- Header putih: logo kiri, menu tengah, aksi kanan -----------------------
    header = tk.Frame(page, bg=T.CARD)
    header.pack(side="top", fill="x")
    hin = tk.Frame(header, bg=T.CARD)
    hin.pack(fill="x", padx=px(36), pady=px(10))
    hin.grid_columnconfigure(1, weight=1)
    logo = sakinah_logo("clean", px(150))
    brand = tk.Label(hin, image=logo, bg=T.CARD, cursor="hand2") if logo else tk.Label(
        hin, text="Sakinah Mart", font=F(16, "bold"), fg=T.PRIMARY, bg=T.CARD, cursor="hand2")
    brand._logo = logo
    brand.grid(row=0, column=0, sticky="w")
    brand.bind("<Button-1>", lambda e: scroll.scroll_top())
    nav = tk.Frame(hin, bg=T.CARD)
    nav.grid(row=0, column=1)
    links = (("Beranda", scroll.scroll_top), ("Produk", enter_catalog), ("Kategori", goto_categories),
             ("Tentang Kami", about), ("Kontak", contact))
    for i, (txt, cmd) in enumerate(links):
        col = tk.Frame(nav, bg=T.CARD)
        col.pack(side="left", padx=px(16))
        pro_link(col, txt, cmd, T.CARD, T.PRIMARY if i == 0 else T.TEXT, T.PRIMARY, F(10, "bold")).pack()
        tk.Frame(col, bg=T.PRIMARY if i == 0 else T.CARD, height=2, width=px(28)).pack(pady=(px(3), 0))
    right = tk.Frame(hin, bg=T.CARD)
    right.grid(row=0, column=2, sticky="e")
    pro_cart_icon(right, cart_count(), open_cart, T.CARD).pack(side="left", padx=(0, px(12)))
    pro_button(right, "Login Pengelola  →", self.show_staff_login, "dark", font=F(9, "bold"), padx=16, pady=10,
               parent_bg=T.CARD).pack(side="left", padx=(0, px(10)))
    pro_button(right, "Akun / Daftar", open_account, "outline", font=F(9, "bold"), padx=16, pady=10,
               parent_bg=T.CARD).pack(side="left")
    tk.Frame(page, bg=T.BORDER, height=1).pack(side="top", fill="x")
    scroll.pack(fill="both", expand=True)

    # ---- Isi halaman --------------------------------------------------------------
    body = tk.Frame(inner, bg=bg)
    body.pack(fill="both", expand=True, padx=px(16), pady=(0, px(8)))
    # Desain Beranda premium: hero, gedung, keunggulan dan Instagram satu komposisi.
    # Komponen lain tetap menggunakan implementasi lama.
    pro_build_premium_landing(body, enter_catalog, goto_categories).pack(fill="x")
    cats = pro_build_categories(body, bg, self.store.categories(), lambda n: enter_catalog(n),
                                lambda: enter_catalog("Semua kategori"))
    cats.pack(fill="x", pady=(px(12), px(10)))
    cat_anchor["w"] = cats
    foot = tk.Frame(body, bg=bg)
    foot.pack(fill="x", pady=(px(14), px(10)), padx=px(8))
    tk.Label(foot, text="Ikuti kami   @alifathonii   @auliaadyllc", font=F(8), fg=T.MUTED, bg=bg).pack(side="left")
    tk.Label(foot, text="© Sakinah Mart", font=F(8), fg=T.MUTED, bg=bg).pack(side="right")


# ------------------------------------------------------------------------------
#  Pilihan peran pengelola (logika login identik dengan versi lama)
# ------------------------------------------------------------------------------
def pro_show_staff_login(self):
    """Pilihan peran yang konsisten dengan beranda, tanpa mengubah autentikasi."""
    self.clear_root()
    bg = T.BG
    panel = tk.Frame(self.root, bg=bg)
    panel.pack(fill="both", expand=True)

    def build_chooser():
        for w in panel.winfo_children():
            w.destroy()
        top = tk.Frame(panel, bg=T.CARD, height=px(86))
        top.pack(fill="x")
        top.pack_propagate(False)
        bar = tk.Frame(top, bg=T.CARD)
        bar.pack(fill="both", expand=True, padx=px(46))
        logo = sakinah_logo("clean", px(150))
        if logo:
            lb = tk.Label(bar, image=logo, bg=T.CARD)
            lb.image = logo
            lb.pack(side="left", pady=px(8))
        else:
            tk.Label(bar, text="Sakinah Mart", font=F(18,"bold"), bg=T.CARD, fg=T.PRIMARY).pack(side="left")
        pro_button(bar, "Kembali ke Beranda", self.show_login, "outline", font=F(9,"bold"),
                   padx=17, pady=9, parent_bg=T.CARD).pack(side="right", pady=px(20))
        tk.Frame(panel, height=1, bg=T.BORDER).pack(fill="x")
        content = tk.Frame(panel, bg=bg)
        content.pack(fill="both", expand=True)
        middle = tk.Frame(content, bg=bg)
        middle.place(relx=.5, rely=.47, anchor="center")
        tk.Label(middle, text="AKSES PENGELOLA", font=F(9,"bold"), fg=T.PRIMARY, bg=bg).pack(pady=(0,px(12)))
        tk.Label(middle, text="Selamat datang kembali", font=F(25,"bold"), fg=T.TEXT, bg=bg).pack()
        tk.Label(middle, text="Pilih jenis akun untuk melanjutkan ke sistem inventaris.",
                 font=F(11), fg=T.MUTED, bg=bg).pack(pady=(px(9),px(32)))
        row = tk.Frame(middle, bg=bg)
        row.pack()
        for role, title, desc, glyph in (("Admin", "Administrator", "Kelola persediaan, laporan dan pengaturan", "A"),
                                         ("Staf", "Staf Gudang", "Catat transaksi dan pantau stok barang", "S")):
            card = tk.Frame(row, bg=T.CARD, highlightbackground=T.BORDER, highlightthickness=1,
                            width=px(310), height=px(216), cursor="hand2")
            card.pack(side="left", padx=px(12))
            card.pack_propagate(False)
            head = tk.Frame(card, bg=T.CARD)
            head.pack(fill="x", padx=px(24), pady=(px(24),px(12)))
            dot = tk.Label(head, text=glyph, width=3, height=2, bg=T.PRIMARY_SOFT,
                           fg=T.PRIMARY, font=F(14,"bold"), cursor="hand2")
            dot.pack(side="left")
            arrow = tk.Label(head, text="→", bg=T.CARD, fg=T.PRIMARY, font=F(18,"bold"), cursor="hand2")
            arrow.pack(side="right")
            title_label = tk.Label(card, text=title, bg=T.CARD, fg=T.TEXT,
                                   font=F(15,"bold"), anchor="w", cursor="hand2")
            title_label.pack(fill="x", padx=px(24))
            desc_label = tk.Label(card, text=desc, bg=T.CARD, fg=T.MUTED, font=F(9),
                                  wraplength=px(245), anchor="w", justify="left", cursor="hand2")
            desc_label.pack(fill="x", padx=px(24), pady=(px(8),0))
            def recolor(hover, c=card, hs=head, d=dot, ar=arrow, title=title_label, desc=desc_label):
                color = T.PRIMARY_SOFT if hover else T.CARD
                c.configure(bg=color, highlightbackground=T.PRIMARY if hover else T.BORDER)
                for wid in (hs, ar, title, desc):
                    wid.configure(bg=color)
            for wid in (card,head,dot,arrow,title_label,desc_label):
                wid.bind("<Enter>", lambda e, rr=recolor: rr(True))
                wid.bind("<Leave>", lambda e, rr=recolor: rr(False))
                wid.bind("<Button-1>", lambda e, r=role: open_role_login(r))
        tk.Label(middle, text="Akses aman untuk operasional Sakinah Mart",
                 fg=T.MUTED, bg=bg, font=F(9)).pack(pady=(px(26),0))

    def open_role_login(role):
        for w in panel.winfo_children():
            w.destroy()
        host = tk.Frame(panel, bg=bg)
        host.pack(fill="both", expand=True)
        head = tk.Frame(host, bg=T.CARD, height=px(66))
        head.pack(fill="x")
        head.pack_propagate(False)
        hin = tk.Frame(head, bg=T.CARD)
        hin.pack(fill="both", expand=True, padx=px(40))
        tk.Label(hin, text=f"Masuk sebagai {role}", bg=T.CARD, fg=T.TEXT,
                 font=F(12,"bold")).pack(side="left", pady=px(18))
        pro_button(hin, "Kembali ke Pilihan Akun", build_chooser, "outline", font=F(9,"bold"),
                   padx=15, pady=8, parent_bg=T.CARD).pack(side="right", pady=px(10))
        login = LoginPage(host, self)
        login.pack(fill="both", expand=True)
        login.expected_role = role
        login.user_var.set("staf" if role == "Staf" else "admin")
        original_submit = login.submit
        def submit_role(event=None):
            user = self.store.find_user(login.user_var.get())
            if user and user.get("role") != role:
                login.msg.configure(text=f"Akun ini bukan akun {role}.")
                login.pwd_var.set("")
                return
            return original_submit(event)
        login.submit = submit_role
        login.entry_pwd.bind("<Return>", submit_role)
        login.btn.configure(command=submit_role)
    build_chooser()


# ------------------------------------------------------------------------------
#  Sidebar pengelola, navigasi, KPI, gaya ttk
# ------------------------------------------------------------------------------
def pro_nav_paint(self, hover):
    if self.active:
        bg, fg, bar = T.SIDEBAR_ACTIVE, "#FFFFFF", T.ACCENT
    else:
        bg = T.SIDEBAR_HOVER if hover else T.SIDEBAR
        fg, bar = T.SIDEBAR_TEXT, bg
    for w in self.parts:
        w.configure(bg=bg)
    if not str(self.count.cget("text")).strip():   # lencana jumlah tetap merah bila terisi
        self.count.configure(bg=bg)
    self.bar.configure(bg=bar)
    self.text.configure(fg=fg)
    self.icon.configure(fg=fg)
    self.hint.configure(fg=T.SIDEBAR_MUTED)


def pro_build_sidebar(self):
    side = tk.Frame(self.shell, bg=T.SIDEBAR, width=px(256))
    side.grid(row=0, column=0, sticky="ns")
    side.grid_propagate(False)
    plate = tk.Frame(side, bg=T.SIDEBAR)
    plate.pack(side="top", fill="x", padx=px(16), pady=(px(18), 0))
    card = tk.Frame(plate, bg="#FFFFFF")
    card.pack(fill="x")
    logo = sakinah_logo("clean", px(176))
    if logo:
        lb = tk.Label(card, image=logo, bg="#FFFFFF")
        lb._logo = logo
    else:
        lb = tk.Label(card, text="Sakinah Mart", font=F(14, "bold"), fg=T.PRIMARY, bg="#FFFFFF")
    lb.pack(pady=px(10))
    self.brand_sub = tk.Label(side, text="", font=F(9, "bold"), fg=T.ACCENT, bg=T.SIDEBAR, anchor="center")
    self.brand_sub.pack(side="top", fill="x", pady=(px(10), px(6)))
    self.update_branding()

    bottom = tk.Frame(side, bg=T.SIDEBAR)
    bottom.pack(side="bottom", fill="x", padx=px(14), pady=(px(8), px(12)))
    tk.Frame(bottom, bg=T.SIDEBAR_HOVER, height=1).pack(fill="x", pady=(0, px(10)))
    user_card = tk.Frame(bottom, bg=T.SIDEBAR_HOVER)
    user_card.pack(fill="x")
    initial = (str(self.user_name or self.user or "?").strip()[:1] or "?").upper()
    av = tk.Canvas(user_card, width=px(36), height=px(36), bg=T.SIDEBAR_HOVER, highlightthickness=0, bd=0)
    av.create_oval(1, 1, px(35), px(35), fill=T.ACCENT, outline=T.ACCENT)
    av.create_text(px(18), px(18), text=initial, fill=T.SIDEBAR, font=F(12, "bold"))
    av.pack(side="left", padx=px(10), pady=px(9))
    info = tk.Frame(user_card, bg=T.SIDEBAR_HOVER)
    info.pack(side="left", fill="x", expand=True, padx=(0, px(6)))
    tk.Label(info, text=trunc(self.user_name, 20), font=F(10, "bold"), fg="#FFFFFF",
             bg=T.SIDEBAR_HOVER, anchor="w").pack(fill="x")
    tk.Label(info, text=f"{self.role}  •  {self.user}", font=F(8), fg=T.SIDEBAR_MUTED,
             bg=T.SIDEBAR_HOVER, anchor="w").pack(fill="x")
    RoundButton(bottom, "Keluar", self.logout, bg=T.SIDEBAR_ACTIVE, fg="#FFFFFF", radius=12,
                padx=14, pady=8, parent_bg=T.SIDEBAR).pack(fill="x", pady=(px(10), 0))

    tk.Label(side, text="MENU UTAMA", font=F(7, "bold"), fg=T.SIDEBAR_MUTED, bg=T.SIDEBAR, anchor="w").pack(
        side="top", fill="x", padx=px(20), pady=(px(4), px(4)))
    nav = tk.Frame(side, bg=T.SIDEBAR, height=px(420))
    nav.pack(side="top", fill="both", expand=True, padx=px(8), pady=(0, px(4)))
    nav.pack_propagate(True)
    self.nav_items = {}
    for key, icon, label, hint in self.NAV:
        item = NavItem(nav, icon, label, hint, lambda k=key: self.go(k))
        item.configure(height=px(36))
        item.pack(side="top", fill="x", expand=False, pady=px(1))
        item.pack_propagate(False)
        self.nav_items[key] = item
    for item in self.nav_items.values():
        item._paint(False)


def pro_kpi_init(self, master, icon, title, accent=None, soft=None, command=None):
    accent = accent or T.PRIMARY
    soft = soft or T.PRIMARY_SOFT
    tk.Frame.__init__(self, master, bg=T.CARD, highlightthickness=1, highlightbackground=T.BORDER)
    tk.Frame(self, bg=accent, width=px(4)).pack(side="left", fill="y")     # aksen solid, tanpa gradasi
    body = tk.Frame(self, bg=T.CARD)
    body.pack(side="left", fill="both", expand=True)
    pad = px(16)
    top = tk.Frame(body, bg=T.CARD)
    top.pack(fill="x", padx=pad, pady=(pad, 0))
    badge_lbl = tk.Label(top, text=icon, font=FE(14), bg=soft, fg=accent, width=3, pady=px(3))
    badge_lbl.pack(side="left")
    tk.Label(top, text=title, font=F(9, "bold"), fg=T.MUTED, bg=T.CARD).pack(side="left", padx=(px(10), 0))
    self.value = tk.Label(body, text="-", font=F(21, "bold"), fg=T.TEXT, bg=T.CARD, anchor="w")
    self.value.pack(fill="x", padx=pad, pady=(px(8), 0))
    self.sub = tk.Label(body, text="", font=F(9), fg=T.MUTED, bg=T.CARD, anchor="w")
    self.sub.pack(fill="x", padx=pad, pady=(0, pad))
    self.accent = accent
    if command:
        self.configure(cursor="hand2")
        for w in (self, body, top, badge_lbl, self.value, self.sub):
            w.bind("<Button-1>", lambda e: command(), add="+")


_pro_prev_styles = App.setup_styles


def pro_setup_styles(self):
    _pro_prev_styles(self)
    s = ttk.Style(self.root)
    s.configure("Pat.Treeview", background=T.CARD, fieldbackground=T.CARD, foreground=T.TEXT,
                rowheight=px(34), borderwidth=0, font=F(9))
    s.configure("Pat.Treeview.Heading", background=T.HEAD, foreground=T.MUTED, relief="flat",
                font=F(9, "bold"), padding=(px(8), px(8)))
    s.map("Pat.Treeview", background=[("selected", T.PRIMARY_SOFT2)], foreground=[("selected", T.TEXT)])
    s.configure("Vertical.TScrollbar", background=T.BORDER, troughcolor=T.BG, bordercolor=T.BG,
                arrowcolor=T.MUTED, relief="flat")


# ------------------------------------------------------------------------------
#  Katalog & keranjang pelanggan (logika identik dengan versi lama)
# ------------------------------------------------------------------------------
def pro_render_products(self):
    """Katalog pelanggan: kartu produk membulat, 12/24/48 produk per halaman."""
    if not hasattr(self, "grid") or not self.grid.winfo_exists():
        return
    C = self._storefront_colors
    for widget in self.grid.winfo_children():
        widget.destroy()
    q = self.query.get().strip().casefold()
    cat = self.category.get()
    products = []
    for p in self.store.sorted_products(active_only=True):
        searchable = " ".join(str(p.get(k, "")) for k in ("nama", "kode", "kategori")).casefold()
        if q and q not in searchable:
            continue
        if cat != "Semua kategori" and p.get("kategori") != cat:
            continue
        if not self.store.sellable(p["kode"]):
            continue
        if self.only_favorites.get() and p["kode"] not in self.favorites:
            continue
        products.append(p)
    mode = self.sort_mode.get()
    if mode == "Nama A–Z":
        products.sort(key=lambda x: x.get("nama", "").casefold())
    elif mode == "Harga terendah":
        products.sort(key=lambda x: int(x.get("harga", 0)))
    elif mode == "Harga tertinggi":
        products.sort(key=lambda x: int(x.get("harga", 0)), reverse=True)
    elif mode == "Stok terbanyak":
        products.sort(key=lambda x: self.store.stock_of(x["kode"]), reverse=True)

    total = len(products)
    size = self._page_size()
    pages = max(1, int(math.ceil(total / float(size))))
    self.page_index = max(0, min(int(getattr(self, "page_index", 0)), pages - 1))
    visible = products[self.page_index * size:(self.page_index + 1) * size]
    if hasattr(self, "catalog_summary"):
        self.catalog_summary.configure(text=f"▣  {total} produk tersedia")
    self._render_pager(total, pages)

    if not products:
        empty = tk.Frame(self.grid, bg=SK["white"], padx=px(24), pady=px(36),
                         highlightthickness=1, highlightbackground=SK["line"])
        empty.pack(fill="x", padx=px(8), pady=px(8))
        glyph = sk_icon("search", px(40), SK["green"], circle=SK["soft"])
        if glyph is not None:
            glyph_label = tk.Label(empty, image=glyph, bg=SK["white"])
            glyph_label.image = glyph
            glyph_label.pack()
        tk.Label(empty, text="Belum ada produk yang cocok", font=F(13, "bold"), fg=SK["text"],
                 bg=SK["white"]).pack(pady=(px(10), 0))
        tk.Label(empty, text="Coba kata kunci lain atau ubah filter kategori/favorit.", font=F(9),
                 fg=SK["muted"], bg=SK["white"]).pack(pady=(px(5), 0))
        return

    available = self.grid.winfo_width()
    if available < px(300):
        available = max(self.customer_main.winfo_width() - px(40), px(900))
    cols = self._calc_cols(available)
    self._cols = cols
    for col in range(3):
        self.grid.columnconfigure(col, weight=1 if col < cols else 0, uniform="customer-product")
    cells = []
    for i, p in enumerate(visible):
        cell, card = sk_build_product_card(self, self.grid, p, C)
        cell.grid(row=i // cols, column=i % cols, sticky="nsew", padx=px(8), pady=px(10))
        cells.append((cell, card))
    # Seragamkan tinggi seluruh kartu agar baris rapi.
    self.grid.update_idletasks()
    tallest = max(card.winfo_reqheight() for _c, card in cells) + px(18)
    for cell, _card in cells:
        cell.configure(height=tallest)


def pro_show_cart(self):
    win = tk.Toplevel(self.app.root)
    win.title("Keranjang Belanja — Sakinah Mart")
    win.configure(bg=T.BG)
    win.geometry(f"{px(780)}x{px(620)}")
    win.transient(self.app.root)
    outer = tk.Frame(win, bg=T.BG, padx=px(24), pady=px(20))
    outer.pack(fill="both", expand=True)
    tk.Label(outer, text="Keranjang Belanja", font=F(19, "bold"), fg=T.TEXT, bg=T.BG).pack(anchor="w")
    tk.Label(outer, text="Periksa pesanan Anda sebelum checkout.", font=F(9), fg=T.MUTED, bg=T.BG).pack(
        anchor="w", pady=(px(2), 0))
    listbox = tk.Frame(outer, bg=T.BG)
    listbox.pack(fill="both", expand=True, pady=px(12))
    total_var = tk.StringVar()

    def refresh():
        for w in listbox.winfo_children():
            w.destroy()
        total = 0
        if not self.cart:
            tk.Label(listbox, text="Keranjang masih kosong.", font=F(11), fg=T.MUTED, bg=T.BG).pack(pady=px(40))
        for key, qty in list(self.cart.items()):
            code, mode = _sm_cart_unpack(key)
            p = self.store.products.get(code)
            if not p:
                self.cart.pop(key, None)
                continue
            opt = next((o for o in _sm_sale_options(p) if o["key"] == mode), _sm_sale_options(p)[0])
            line = int(opt["price"]) * int(qty)
            total += line
            row = tk.Frame(listbox, bg=T.CARD, padx=px(14), pady=px(10),
                           highlightthickness=1, highlightbackground=T.BORDER)
            row.pack(fill="x", pady=px(4))
            info = tk.Frame(row, bg=T.CARD)
            info.pack(side="left")
            tk.Label(info, text=p["nama"], bg=T.CARD, fg=T.TEXT, font=F(10, "bold"), anchor="w").pack(anchor="w")
            tk.Label(info, text=f"{rupiah(opt['price'])} × {qty} {opt['unit']}", bg=T.CARD, fg=T.MUTED,
                     font=F(8), anchor="w").pack(anchor="w")
            flat_button(row, "Hapus", lambda k=key: (self.cart.pop(k, None), refresh()), bg=T.DANGER_SOFT,
                        fg=T.DANGER, font=F(8, "bold"), padx=px(10), pady=px(5)).pack(side="right")
            tk.Label(row, text=rupiah(line), bg=T.CARD, fg=T.PRIMARY, font=F(11, "bold")).pack(side="right", padx=px(14))
        total_var.set("Total pesanan: " + rupiah(total))
        self.update_cart_button()

    refresh()
    tk.Label(outer, textvariable=total_var, font=F(15, "bold"), fg=T.PRIMARY, bg=T.BG).pack(anchor="e", pady=px(8))
    buttons = tk.Frame(outer, bg=T.BG)
    buttons.pack(fill="x")
    pro_button(buttons, "Lanjut Checkout", lambda: self.checkout(win), "primary", font=F(10, "bold"),
               padx=20, pady=10, parent_bg=T.BG).pack(side="right")
    pro_button(buttons, "Tutup", win.destroy, "outline", font=F(10, "bold"), padx=20, pady=10,
               parent_bg=T.BG).pack(side="right", padx=px(8))


# ------------------------------------------------------------------------------
#  Pemasangan lapisan (urutan terakhir = implementasi final yang dipakai aplikasi)
# ------------------------------------------------------------------------------
apply_palette(STATE["dark"])
NavItem._paint = pro_nav_paint
KpiCard.__init__ = pro_kpi_init
App.setup_styles = pro_setup_styles
App.build_sidebar = pro_build_sidebar
# ------------------------------------------------------------------------------
#  Tampilan login premium: foto eksternal Pillow, tanpa embedding gambar.
# ------------------------------------------------------------------------------
def premium_login_bg(self, _=None):
    cv = self.canvas
    w, h = cv.winfo_width(), cv.winfo_height()
    cv.delete("login_bg")
    cv.create_rectangle(0, 0, w, h, fill=T.BG, outline="", tags="login_bg")
    cv.create_oval(-w*.3, -h*.8, w*.45, h*.5,
                   fill="#EDF6EE", outline="", tags="login_bg")
    cv.create_oval(w*.85, h*.63, w*1.3, h*1.5,
                   fill="#E5F2E7", outline="", tags="login_bg")
    cv.tag_lower("login_bg")


def premium_login_card(self):
    """Desain login dua kolom; proses autentikasi tetap memakai LoginPage.submit."""
    self.card = tk.Frame(self.canvas, bg=T.CARD, highlightthickness=1,
                         highlightbackground="#DAE8DE")
    self.card.place(relx=.5, rely=.5, anchor="center")
    left = tk.Frame(self.card, bg="#E6F2E8", width=px(360), height=px(470))
    left.pack(side="left", fill="y")
    left.pack_propagate(False)
    tk.Frame(left, bg="#E6F2E8", height=px(17)).pack()
    tk.Label(left, text="SAKINAH MART", bg="#E6F2E8", fg=T.PRIMARY,
             font=F(9,"bold")).pack(anchor="w", padx=px(24), pady=(px(9),px(8)))
    photo = None
    try:
        if PIL_OK:
            from PIL import ImageOps, ImageDraw
            path = branding_path("gedung_sakinah")
            if path:
                with Image.open(path) as source:
                    image = ImageOps.fit(source.convert("RGB"), (px(312),px(252)),
                                         Image.Resampling.LANCZOS, centering=(.5,.52))
                m = Image.new("L", image.size, 0)
                ImageDraw.Draw(m).rounded_rectangle((0,0,image.width-1,image.height-1), radius=px(15), fill=255)
                base = Image.new("RGBA", image.size, "#E6F2E8")
                base.paste(image, (0,0), m)
                photo = ImageTk.PhotoImage(base)
    except (OSError,ValueError,tk.TclError) as error:
        print(f"[Login] Foto gedung tidak dapat dimuat: {error}", file=sys.stderr)
    if photo:
        lb = tk.Label(left, image=photo, bg="#E6F2E8")
        lb.image = photo
        lb.pack(padx=px(24), pady=(0,px(16)))
    else:
        placeholder = tk.Frame(left, width=px(312), height=px(252), bg="#CCE5D2")
        placeholder.pack(padx=px(24), pady=(0,px(16)))
        placeholder.pack_propagate(False)
        tk.Label(placeholder, text="Sakinah Mart", font=F(19,"bold"),
                 bg="#CCE5D2",fg=T.PRIMARY).pack(expand=True)
    tk.Label(left, text="Kelola toko dengan lebih mudah.", bg="#E6F2E8",
             fg=T.TEXT, font=F(13,"bold"), wraplength=px(300)).pack(anchor="w", padx=px(24))
    tk.Label(left, text="Pantau stok, transaksi, dan laporan dalam satu tempat.",
             bg="#E6F2E8", fg=T.MUTED, font=F(9), wraplength=px(298),
             justify="left").pack(anchor="w", padx=px(24), pady=(px(8),0))

    right = tk.Frame(self.card, bg=T.CARD, width=px(425), height=px(470))
    right.pack(side="left", fill="both")
    right.pack_propagate(False)
    form = tk.Frame(right, bg=T.CARD)
    form.pack(fill="both", expand=True, padx=px(40), pady=(px(26),px(18)))
    logo = sakinah_logo("clean", px(142))
    if logo:
        brand = tk.Label(form, image=logo, bg=T.CARD, anchor="w")
        brand.image = logo
        brand.pack(anchor="w", pady=(0,px(13)))
    tk.Label(form, text="Selamat datang kembali", font=F(19,"bold"), fg=T.TEXT,
             bg=T.CARD, anchor="w").pack(fill="x")
    tk.Label(form, text="Masuk ke akun pengelola Sakinah Mart", font=F(9), fg=T.MUTED,
             bg=T.CARD, anchor="w").pack(fill="x", pady=(px(4),px(18)))
    tk.Label(form, text="Nama pengguna", font=F(9,"bold"), fg=T.TEXT,
             bg=T.CARD, anchor="w").pack(fill="x")
    self.entry_name = styled_entry(form, self.user_var, width=32, font=F(10))
    self.entry_name.pack(fill="x", ipady=px(8), pady=(px(6),px(12)))
    tk.Label(form, text="Kata sandi", font=F(9,"bold"), fg=T.TEXT,
             bg=T.CARD, anchor="w").pack(fill="x")
    pwd_row = tk.Frame(form, bg=T.CARD)
    pwd_row.pack(fill="x", pady=(px(6),0))
    self.entry_pwd = styled_entry(pwd_row, self.pwd_var, width=23,
                                  font=F(10), show="•")
    self.entry_pwd.pack(side="left",fill="x",expand=True,ipady=px(8))
    self.eye = flat_button(pwd_row, "Lihat", self.toggle_pwd,
                           bg=T.PRIMARY_SOFT,font=F(9,"bold"),padx=px(12),pady=px(9))
    self.eye.pack(side="left",padx=(px(8),0))
    self.entry_pwd.bind("<Return>", self.submit)
    self.entry_name.bind("<Return>",lambda e:self.entry_pwd.focus_set())
    self.msg = tk.Label(form, text="",font=F(9),fg=T.DANGER,bg=T.CARD,anchor="w",justify="left")
    self.msg.pack(fill="x",pady=(px(7),px(6)))
    self.btn = RoundButton(form,"Masuk ke Dashboard",self.submit,font=F(10,"bold"),
                           pady=px(12),radius=12)
    self.btn.pack(fill="x")
    tk.Label(form,text="Akses khusus Administrator dan Staf Gudang",bg=T.CARD,
             fg=T.MUTED,font=F(8)).pack(anchor="center",pady=(px(16),0))
    self.entry_pwd.focus_set()

LoginPage.build_card = premium_login_card
LoginPage.draw_background = premium_login_bg

App.show_about_page = pro_show_about_page
App.show_login = pro_show_landing
App.show_staff_login = pro_show_staff_login
CustomerStorefront.render_products = pro_render_products
CustomerStorefront.show_cart = pro_show_cart


def run_pro_design_tests():
    """python Sakinah_Mart_Inventory_Professional.py --test-pro  (uji struktur lapisan desain, tanpa GUI)."""
    ok, bad = [], []

    def check(name, cond):
        (ok if cond else bad).append(name)

    check("palet primary", LIGHT["PRIMARY"] == "#087A3D")
    check("palet accent lime", LIGHT["ACCENT"] == "#B5D928")
    check("palet sidebar dark green", LIGHT["SIDEBAR"] == "#153D2B")
    check("palet background", LIGHT["BG"] == "#F7FAF5" and LIGHT["BORDER"] == "#E5ECE6" and LIGHT["MUTED"] == "#718078")
    check("show_login = landing pro", App.show_login is pro_show_landing)
    check("show_staff_login pro", App.show_staff_login is pro_show_staff_login)
    check("sidebar pro", App.build_sidebar is pro_build_sidebar)
    check("katalog pro", CustomerStorefront.render_products is pro_render_products)
    check("keranjang pro", CustomerStorefront.show_cart is pro_show_cart)
    check("checkout lama utuh", CustomerStorefront.checkout is _sm_checkout_units_with_vouchers)
    check("add_cart lama utuh", CustomerStorefront.add_cart is _sm_add_cart_unit)
    check("show_customer_home utuh", App.show_customer_home is _app_show_customer_home)
    check("15 menu navigasi", len(App.NAV) == 15)
    check("menu = halaman", {n[0] for n in App.NAV} == set(App.PAGE_CLASSES))
    if PIL_OK:
        src = _pro_source_image()
        check("foto sumber utuh", src.width >= 1000)
    for name in ok:
        print("  OK  ", name)
    for name in bad:
        print("  GAGAL", name)
    print(f"Pengujian desain profesional: {len(ok)} lulus, {len(bad)} gagal.")
    if bad:
        sys.exit(1)


if __name__ == "__main__" and "--test-pro" in sys.argv:
    run_pro_design_tests()



# ==============================================================================
# PERBAIKAN KONTRAS DASHBOARD ADMIN - tema gelap/terang
# Tombol topbar harus selalu kontras dan tetap dapat diklik pada kedua tema.
# Tidak menyentuh fungsi keranjang, transaksi, persediaan, atau halaman pelanggan.
# ==============================================================================
_DARK_ADMIN_CONTRAST = {
    "BG": "#0B1C14", "CARD": "#132B1E", "BORDER": "#315440",
    "TEXT": "#F0FBF3", "MUTED": "#AECBB8", "SUBTLE": "#8FAB98",
    "CHIP": "#254635", "INPUT": "#1A3929", "HEAD": "#1D3C2B",
    "ZEBRA": "#11271B", "SUCCESS_SOFT": "#214632",
    "INFO_SOFT": "#1A3847", "WARN_SOFT": "#42351D",
}
DARK.update(_DARK_ADMIN_CONTRAST)

_admin_previous_show_main = App.show_main


def _admin_header_button(parent, title, action, important=False):
    """Tombol header eksplisit, bukan warna hex terang yang menghilang di mode gelap."""
    if important:
        color_bg = T.PRIMARY_SOFT2 if not STATE["dark"] else "#275B3F"
        color_fg = T.PRIMARY_DARK if not STATE["dark"] else "#F2FFF4"
    else:
        color_bg = T.CHIP
        color_fg = T.TEXT
    btn = tk.Label(parent, text=title, font=F(9, "bold"),
                   bg=color_bg, fg=color_fg, padx=px(11), pady=px(7),
                   cursor="hand2", borderwidth=0)
    btn.pack(side="right", padx=(px(7), 0))
    btn.bind("<Button-1>", lambda _event: action())
    btn.bind("<Enter>", lambda _event: btn.configure(bg=T.PRIMARY_SOFT2 if not STATE["dark"] else "#32654A"))
    btn.bind("<Leave>", lambda _event: btn.configure(bg=color_bg))
    return btn


def _admin_fix_header(self):
    """Bersihkan tombol header lama, tampilkan kembali fitur wajib dengan kontras jelas."""
    if not getattr(self, "bell", None) or not self.bell.winfo_exists():
        return
    right = self.bell.master
    # Tiga label lama berpotensi menjadi kotak pucat tanpa tulisan pada tema gelap.
    # Hanya hapus tombol tindakan; label clock/status/notifikasi tidak diubah.
    for child in tuple(right.winfo_children()):
        if not isinstance(child, tk.Label) or child in (self.bell, self.role_lbl):
            continue
        try:
            caption = str(child.cget("text"))
        except tk.TclError:
            continue
        if ("Layar penuh" in caption or "Gelap" in caption or "Terang" in caption
                or "Cari…" in caption or "Cari..." in caption):
            child.destroy()

    # Kanan-ke-kiri menggunakan side=right: kontrol utama tetap ada meski tema berubah.
    self.admin_fullscreen_button = _admin_header_button(
        right, "⛶ Layar penuh", self.toggle_fullscreen)
    self.admin_theme_button = _admin_header_button(
        right, "☀ Terang" if STATE["dark"] else "☾ Gelap",
        lambda: toggle_theme(self), important=True)
    self.admin_search_button = _admin_header_button(
        right, "⌕ Cari", lambda: open_palette(self))
    Tooltip(self.admin_search_button, "Cari cepat • Ctrl+K")
    self.bell.configure(bg=T.SUCCESS_SOFT, fg=T.SUCCESS)
    self.role_lbl.configure(bg=T.INFO_SOFT, fg=T.INFO)
    self.bell.bind("<Button-1>", lambda _event: show_notifications(self))
    self.update_alerts()


def admin_show_main_visible_controls(self, user):
    _admin_previous_show_main(self, user)
    _admin_fix_header(self)


App.show_main = admin_show_main_visible_controls


def _admin_safe_refresh_backup(self):
    """Label sidebar lama sudah dihancurkan ketika tema membangun ulang shell."""
    lbl = getattr(self, "backup_lbl", None)
    if lbl is None:
        return
    try:
        if not lbl.winfo_exists():
            return
        entries = self.store.list_backups()
        lbl.configure(text=f"💾 Cadangan terakhir: {entries[0][3]}" if entries else "💾 Belum ada cadangan")
    except (tk.TclError, IndexError, TypeError):
        return

App.refresh_backup = _admin_safe_refresh_backup

# Filter periode di beberapa dashboard memakai latar terang yang ditulis literal.
# Samakan latar dengan tema aktif tanpa mengubah pilihan/aksi filter.
_admin_old_segmented_init = Segmented.__init__

def _admin_segmented_init(self, master, options, variable, command=None, bg=None,
                          font=None, padx=12, pady=5, gap=6, fill=False, normal_bg=None):
    if STATE["dark"] and str(normal_bg or "").lower() in ("#e6f1e8", "#e8f4ec", "#ffffff"):
        normal_bg = T.CHIP
    _admin_old_segmented_init(self, master, options, variable, command=command, bg=bg,
                          font=font, padx=padx, pady=pady, gap=gap, fill=fill,
                          normal_bg=normal_bg)

Segmented.__init__ = _admin_segmented_init


# ==============================================================================
# KONTRAS INPUT ADMIN DI SEMUA HALAMAN (LIGHT / DARK)
# Memperbaiki input teks, dropdown, kalender, Treeview tanpa mengubah logika.
# ==============================================================================

def _admin_input_theme_styles(app):
    """Set warna field untuk seluruh state ttk (normal, readonly, focus, disabled)."""
    st = ttk.Style(app.root)
    st.configure("TEntry", fieldbackground=T.INPUT, foreground=T.TEXT,
                 insertcolor=T.TEXT, background=T.INPUT, bordercolor=T.BORDER,
                 lightcolor=T.BORDER, darkcolor=T.BORDER, padding=px(5))
    st.map("TEntry",
           fieldbackground=[("disabled", T.CHIP), ("readonly", T.INPUT), ("!disabled", T.INPUT)],
           foreground=[("disabled", T.MUTED), ("!disabled", T.TEXT)],
           bordercolor=[("focus", T.PRIMARY), ("!focus", T.BORDER)])
    st.configure("TCombobox", fieldbackground=T.INPUT, foreground=T.TEXT,
                 background=T.CHIP, arrowcolor=T.TEXT, bordercolor=T.BORDER,
                 lightcolor=T.BORDER, darkcolor=T.BORDER, selectbackground=T.PRIMARY_SOFT2,
                 selectforeground=T.TEXT, padding=px(5))
    st.map("TCombobox",
           fieldbackground=[("disabled", T.CHIP), ("readonly", T.INPUT), ("!disabled", T.INPUT)],
           foreground=[("disabled", T.MUTED), ("readonly", T.TEXT), ("!disabled", T.TEXT)],
           background=[("active", T.PRIMARY_SOFT2), ("!active", T.CHIP)],
           arrowcolor=[("disabled", T.MUTED), ("!disabled", T.TEXT)],
           bordercolor=[("focus", T.PRIMARY), ("!focus", T.BORDER)])
    st.configure("Pat.Treeview", background=T.CARD, fieldbackground=T.CARD,
                 foreground=T.TEXT)
    st.configure("Pat.Treeview.Heading", background=T.HEAD, foreground=T.TEXT)
    st.map("Pat.Treeview.Heading", background=[("active", T.CHIP)],
           foreground=[("active", T.TEXT)])
    st.map("Pat.Treeview", background=[("selected", T.PRIMARY_SOFT2)],
           foreground=[("selected", T.TEXT)])
    app.root.option_add("*TCombobox*Listbox.background", T.INPUT, 90)
    app.root.option_add("*TCombobox*Listbox.foreground", T.TEXT, 90)
    app.root.option_add("*TCombobox*Listbox.selectBackground", T.PRIMARY_SOFT2, 90)
    app.root.option_add("*TCombobox*Listbox.selectForeground", T.TEXT, 90)
    app.root.option_add("*TCombobox*Listbox.highlightBackground", T.BORDER, 90)


def _admin_repair_text_widgets(parent):
    """Perbaiki widget Tk lama berwarna putih; hanya untuk konten admin.

    Tidak menyentuh foto, grafik, Canvas, atau tombol, sehingga UI lain terjaga.
    """
    for child in parent.winfo_children():
        try:
            if isinstance(child, (tk.Entry, tk.Text, tk.Spinbox, tk.Listbox)):
                opts = {"foreground": T.TEXT, "insertbackground": T.TEXT,
                        "selectbackground": T.PRIMARY_SOFT2,
                        "selectforeground": T.TEXT}
                if isinstance(child, tk.Listbox):
                    opts.pop("insertbackground", None)
                try:
                    if child.cget("state") == "disabled":
                        opts["background"] = T.CHIP
                    else:
                        opts["background"] = T.INPUT
                except tk.TclError:
                    opts["background"] = T.INPUT
                if isinstance(child, tk.Entry):
                    opts.update(disabledbackground=T.CHIP,
                                disabledforeground=T.MUTED,
                                readonlybackground=T.INPUT)
                child.configure(**opts)
            elif isinstance(child, tk.Label) and STATE["dark"]:
                # Ikon emoji tanpa fg di kode lama memakai hitam bawaan pada tema gelap.
                # Jangan mengubah label foto (image) ataupun tombol berwarna.
                try:
                    if not child.cget("image"):
                        fg = str(child.cget("fg")).lower()
                        bg = str(child.cget("bg")).lower()
                        if fg in ("black", "#000000", "#111111", "#222222") and bg in (
                                T.CARD.lower(), T.BG.lower(), T.INPUT.lower()):
                            child.configure(fg=T.TEXT)
                except tk.TclError:
                    pass
            _admin_repair_text_widgets(child)
        except tk.TclError:
            continue


_admin_old_setup_styles_contrast = App.setup_styles

def _admin_setup_styles_contrast(self):
    _admin_old_setup_styles_contrast(self)
    _admin_input_theme_styles(self)

App.setup_styles = _admin_setup_styles_contrast

_admin_old_go_contrast = App.go

def _admin_go_contrast(self, key):
    result = _admin_old_go_contrast(self, key)
    page = self.pages.get(key) if isinstance(getattr(self, "pages", None), dict) else None
    if page is not None:
        _admin_repair_text_widgets(page)
    return result

App.go = _admin_go_contrast

if __name__ == "__main__" and not any(arg.startswith("--test-") for arg in sys.argv):
    main()
    