"""
KASIR PRO - aplikasi kasir offline untuk Windows
Fitur: produk & barcode, impor Data Barang CSV, marketing/rombongan/stiker, stok, metode bayar, cetak struk, buka laci otomatis
       (hanya tunai), laporan harian, log pembukaan laci manual.

Install:  pip install pywin32
Jalankan: python kasir_pro.py
Data tersimpan di file kasir.db (satu folder dengan aplikasi).
"""
import csv
import hashlib
import io
import os
import random
import re
import sqlite3
import sys
import tempfile
import textwrap
import tkinter as tk
from contextlib import contextmanager
from datetime import date, datetime
from tkinter import filedialog, messagebox, simpledialog, ttk

try:
    import win32print
except ImportError:  # supaya file tetap bisa dibuka/diuji di non-Windows
    win32print = None

BASE = os.path.dirname(sys.executable if getattr(sys, "frozen", False)
                       else os.path.abspath(__file__))
DB_PATH = os.environ.get("KASIR_DB", os.path.join(BASE, "kasir.db"))

LACI = ["Standar (pin 2)", "Pin 5", "Tidak ada laci"]
STRUK_MODE = ["Cetak langsung", "Tanya dulu", "Tanpa cetak"]

DEFAULT_SETTING = {
    "nama_toko": "HC PUTRA",
    "alamat": "Jl. Raya No. 1, Batu",
    "pesan1": "Terima kasih",   # pesan di bawah struk (maks. 35 karakter)
    "pesan2": "",
    "pesan3": "",
    "struk": "Cetak langsung",  # Cetak langsung / Tanya dulu / Tanpa cetak
    "bawah": "4",               # baris kosong di bawah struk sebelum dipotong
    "printer": "",          # kosong = printer default Windows
    "lebar": "32",          # 32 = kertas 58mm, 48 = kertas 80mm
    "laci": LACI[0],            # model laci: pin 2 (standar) / pin 5 / tidak ada
    "kasir": "Kasir 1",
    "fee_marketing": "3",       # fee marketing standar (%) bila barang tak punya fee sendiri
    "struk_barcode": "1",       # 1 = angka barcode/kode barang ikut tercetak di struk
}
METODE = ["Tunai", "QRIS", "Transfer", "Debit"]

# tema aplikasi: hitam, aksen oranye sesuai logo
BG, PANEL, ENTRY, FG = "#0f0f0f", "#1b1b1b", "#262626", "#f5f5f5"
MUTED, AKSEN, HIJAU = "#9a9a9a", "#f58634", "#4ade80"

# ---------------------------------------------------------------- logo
# LOGO_UI_B64 : PNG berwarna untuk header aplikasi (struk dicetak standar, tanpa logo)
LOGO_UI_B64 = (
    "iVBORw0KGgoAAAANSUhEUgAAAKsAAABACAMAAABStXdqAAAAwFBMVEX///////7///3+//7//v7//v3//f39/v7//vz//fz+/vz/"
    "/fr/+/r/+fX+9fH+8uf+7OT96tf95NP+z1v6/Pbf8uD83svZ6a781cL70bH6yKnA3oe01V+r0E2oz0aoz0Woz0Soy0iYzVL6waP6"
    "v5P5uI79vzD8t03qr3xgtlwesmwGqlwAqFkAqFgAp1f2nIP3m131iEz0fk30ezX0ei3zdlvzdC1JnD7ybEHzbS3yY0DyYSvwWDbw"
    "TzHvQy/tMigeQPY7AAALq0lEQVR42u2aC3eaSBvHhzqQGLlHJwyaNg0zW5umBS+4iqLf/1u9/wfU4C3Ndrtns+e8z0kNYoQff57r"
    "UPatYT12xd6zfX+xH++d9fnFvl9kbRn/DVbz5qr+ddN656yGiZerbvc/oCuk7PUfHx+/Pj7273pX75m1xbr9z49/1vb1rtt6N6zP"
    "x6wt5n1++AxZQfrYe1c+cMraGTw8PFSsj112Zb5jf71hdw8Pgzti/eri3XvW9YYNHu56nyHsn/1fQjW41d4b/ydYW1UmbSGhsn6v"
    "Rz4AD7jCrg/X19fmB3q9/mlt4OYpXdv8B/3VJCf4XMv64fpQsusPl49pbqlsP4wSncJ0In3ssIzfyXplMPeu3x8MBsinYP0M2D8H"
    "Nx2c5IMn5C2ZksIjIvMCKL06Yayz8WIJm49HWZaP5+M0gN6/jRWyXkHKnQ3ukF8Hj/0uNAzU7R8Nu5XANU9k4gTKgyQdTcC5GKeJ"
    "8O36IzfKlqn9t2AP80Cvx5y7+4f7j5WBdptVxQHoFjcgLzmQFG9NocEJm2RKONv9llUhymXuGvx3sH5/7vV/fP8K4MHDx09kRHvH"
    "bm6CM6QVrduENUHhq9FsMZvMZiMV1A5h8a343LJZUmZ/J8AarN+efjw///h2x7z7LewnwPZYS/1xyUJmNDQVQ1BOJotJGnUo7o9C"
    "iVvuvIxZ+5dZm3PBD3qhEOvtvODj/cOg23K+XISVW2UBILIpQCeziQ4uJqh8mf+NRPvt1J66rP9wvzN4QUteQr31DNIOpw+y6bQm"
    "RXKyrPMns8bLVcDM38P69IR/z31293HPej/oGt4FVHVd+YDJTDUh0umM8pLd4WfF48ydr5bRrzvB04ER7dPz01V3cD/Y2T3C6/aP"
    "L2Q7Rtr8Qg7APlSoXkakk9koYq+QtHm0LJbxb2L99rXXver1n3qs32DtU3RVqF+UCIJA3mILPyG7rlX1RxXqdOhSJbCTLEu9M4nU"
    "YilY5W9i/VrX2Lt+k3XQN5iqZFXu9kvB7Zcvtx6ryi7nboU6nUiSzrSzxWwxcvkJq8n9AqwRO3Zm69Vw49yytvn5gBVNaou1rliP"
    "3Q0arB0mCVUwhubFNK/JP1WnRoWswwp1FIIUmqULvPPPBFC7krU4UdxiR6WXc+KruzPrxYEOWe+2vQt6qjOsEevsk+n+Ba9hjeqz"
    "DvFooC7O3WeLhUuw5gdcHDhMJC6ziYv0OynbtuuLKHLpAE3WXmvbZ10dsnaJVbFGp2UYhrFTS01r1Da9kVQL9BlU3rbzZVEsk5PP"
    "knKduwd0jusHIooTNGh5XpTrzWazTv1DXfc9IRqsQX9HumUNjLN5EUoSa0gIFhPYnmW2deqANtOEOncbunLmo2Usy9U6J6rKigJw"
    "RHdiyWXWI131Bf+HlNPRVJMDIHdVUXbeWSlfkaw2b/THYV6uV6tVWRT5Kwb+Ii/S8702TVofd4Yqi/us2fX5OcVwRtORh7A32u0M"
    "HjA756xtFs5J1rGzDSTe3ta7vFyt1qltOr86F1Ssn3btS8WqLqVFzoLRkJSENxDq8CyqP69kFSzS5AWEa9D+BLKuc+bmK2HZdhX6"
    "NovSCD5jI9goJfB9cL6NNZnqiykcZ3YRaXVczUaOyU991R8v54tiqcFcjikMXWkBltuQtURkpet1au2uK1kjlJi7Pfgv6Jpd7ui3"
    "Gcyvald44qxm5QDzxXyZMpaWRZlbyAnr3OE2l+tVuQqZvyrXEYvi2rHX63KzyVepz48KyltZK5e8NFsbzLBs6glmJymJppp4UaFm"
    "NhPktLlNyGuEGXnrOmaWW6znUbrepPi2twJqmm7Wm5zKhP0LrHDYztG4cuiRijwgq2PmYFD00+ViPp9Xwxal2DICKmI/QRqguGLw"
    "UPgA1FwX3OI5UHMWEyvnTt4syW9lpVTUadZF89ANqup1mK6qztDTuP8gha+2Oclapsj+QM0dFhRlWXimzeJ1LtM1uE2WbpDFPJaD"
    "Nca1FY0U93ZWeAGafb5liMLmzTbM2gNe+j2jXiMI0zmJuliOI9I4WxarwpElpdSIiQIeQJ6QrAsf0palj82yBKRAOchtK9/4zU7n"
    "7bpOR2IXmWYynYQNmRG7VcHCBucm2o5KXS/OFjXpXDuYvphPDUEUlTlQUxatKAdAN1AK5qJcpRAYnoB9JGsEcQ/d/42sNElNp0OB"
    "TNL2Y4g4nYg9LLWF5AGN8cQJk4xG74qUarlF+Zd6F7lO43I1txPc8pxkBWrEeFiWpUspoESwJZtyU7j5Jj9sF/8CK5SbjrJshF9V"
    "vxrtYOv+ZUblwva8QEidYfSm3nCxXI5pAKNT1j3hvMyYKFc52oAUceT7iCVJGRiRlZabJN0UHMibdVFs1uFhr/tG1sWkthlsutvc"
    "wmKOGpGLuKZpuKPZbPFi4zRC8axbGdNAml2WadvmyAMlBVe6zotNQROYxfRmTUnLLzY5RM3rbqX98/XXy6wvRisW9cTdZvEusDgL"
    "s9FoNB6PR1mq49Dedsm7apwVCHWTW7pYUQrzkV/TqpvEhzHSPzk1MHMEWb46ydVvZp2d2GS2SLhJpyH/HdnUJ+OHOy5sm8MPVjbx"
    "t+62bLp+veH7bHufKb9tx/eI0z7npFK+kXU5WZwYvFGjJnDmkftu89VLkTCRDo66fHxY77LqJSWC2fe67Xq7Ko+c7ob12vrA5Z5Q"
    "o0geWZ00OaklSFZnNykwg5oj41Kjs0sdL4tgxx9a9drSaUn/0bAD1k8vS5tdFi+XVaGsKWljiaRZL71V08Arfdjvs68NO2BtLLwg"
    "2n09XjZtnsXu3tOoaIXsX3tM03W7L1aHTJik+Zg0HWdptaK+CxtqB0c2++efL181rPXaI4DtAAyz9o3JPr6FZpz9a9YyXmwf1/x4"
    "6yhi3pUZnJ9tuc13Sft/+6uG7tjg5itrduarzwnPPO4yzKPDGdvp7GjPkb/zMxXveL67FCh898s5/cRo/gk/9z3zp1fMm7uM9huU"
    "YUJprVUcnAhRv6L3p7bqkMfZL0zJODIRegbb51m0ipGULqujkfa2Hfo/KY7XeMbltAnKb46dThDJSDivLMh6Wkee6/pCxUdB7Xh0"
    "IpPJzD569MZCJWhwRX6NfT8eevyFlFqaJPCjodhdLXYM8QfbPbsmXZjM1Wo3ARLHUKsk0ZkwzEsthQgxyVVrHSrE+eFqcEEvMTlv"
    "RxCCm+4I84ZpJjajj6qpy5RSViCeoi9GQ0b1TEizWv41FfV4XuYIwOFIaE0z5mjtMYkrxEHaHGNNhK9JyM0rn0f/GzkBaRpgfDdp"
    "ejsbPzYbCoSCoV4WQwN0JCDRVLa0pmURrl2noUri4l5Acky1hs2yQPuODX7c0msjpN82U7ggwwloJTEY+lrQMcKXBVEhlVP5ppK7"
    "42pJt5feSnUhkJmTeXAWGUahJyNfeYkIFXV9XoahL8j8oRlLX8VeFPsiMKvKKm2tfJMpF47abmucVydRIqqTS4HU0DYlQgD3XaGB"
    "9rMoxgXwRPphEngyNKFABG3ajhQ6FEkAIW1TyyDONAuSUEoRnntKQkwKY4fL9FANs0xrqePREGMIkDosk/ZQJEmcKbzF55FHekta"
    "g0LUBazT7rBhlETQdqR8bsBVMfK1MfwnschEnA1D7g8hmuZMZzGOITUuGD4gshBxHWscV/sUnIocOlKJVCpCtPtnK6X2hASD0mqo"
    "okRH5OahwfDnMsmYnUlA6kQlMfxB2ggDIYZK4li+JteUQxuZxM8UlOKO41S3Osi8RA19OhIuDh6awBESBdJISwoOdGmZ9FSY4FBD"
    "SBwEwnO8QMWx1Aqyafdcu2HS9QSJkq7jGMx2hOt79MA/DlmkEamJL3w3cOwwcOs5w5OCUSQgIpDsNI4aBTBn9z8GlAJmyHDykI7E"
    "HEFTjIgDuxOEjhvgmAJ0zFEISQzrgcuMjsT1Doe4Dl+4jg+Ui6UJtyBU8XEq5meamDoR7etOIHx22MLijU/Zhf+0FmyPt7eOzdiZ"
    "dvh/bUQyCh+e9uoAAAAASUVORK5CYII="
)

# ---------------------------------------------------------------- ESC/POS
INIT = b"\x1b@"
TENGAH = b"\x1b\x61\x01"
KIRI = b"\x1b\x61\x00"
TEBAL_ON = b"\x1b\x45\x01"
TEBAL_OFF = b"\x1b\x45\x00"


def perintah_laci(S) -> bytes:
    if S["laci"] == LACI[2]:
        return b""
    pin = 1 if S["laci"] == LACI[1] else 0
    return b"\x1b\x70" + bytes([pin, 25, 250])  # ESC p m t1 t2


def potong(S) -> bytes:
    """Baris kosong di bawah struk lalu potong kertas."""
    return b"\n" * max(0, min(30, angka(S["bawah"]))) + b"\x1d\x56\x42\x00"


# ---------------------------------------------------------------- util
def num(n: int) -> str:
    return f"{int(n):,}".replace(",", ".")


def rp(n: int) -> str:
    return "Rp " + num(n)


def angka(s: str) -> int:
    d = "".join(c for c in str(s) if c.isdigit())
    return int(d) if d else 0


PPN_PERSEN = 11  # tarif PPN (%), ubah di sini bila perlu


def hari_ini() -> str:
    return date.today().isoformat()


def pasang_ribuan(var, entry=None):
    """Isi kolom otomatis diberi titik ribuan saat diketik: 1500000 -> 1.500.000."""
    sibuk = [False]

    def fmt(*_):
        if sibuk[0]:
            return
        lama = var.get()
        d = "".join(c for c in lama if c.isdigit())
        baru = num(int(d)) if d else ""
        if baru != lama:
            sibuk[0] = True
            var.set(baru)
            sibuk[0] = False
            if entry is not None:
                entry.after_idle(lambda: entry.icursor("end"))

    var.trace_add("write", fmt)


def teks(s: str) -> bytes:
    return s.encode("cp437", errors="replace")


def nama_item(it: dict, S: dict) -> str:
    """Nama barang di struk; bila diaktifkan diikuti angka barcode: 'Banana Strudel 0006551'."""
    kode = str(it.get("kode") or "").strip()
    return f"{it['nama']} {kode}" if S.get("struk_barcode", "1") == "1" and kode else it["nama"]


def baris(kiri: str, kanan: str, L: int) -> str:
    return kiri + " " * max(1, L - len(kiri) - len(kanan)) + kanan + "\n"


# ---------------------------------------------------------------- database
@contextmanager
def conn():
    c = sqlite3.connect(DB_PATH)
    c.row_factory = sqlite3.Row
    try:
        yield c
        c.commit()
    finally:
        c.close()


def init_db():
    with conn() as c:
        c.executescript("""
        CREATE TABLE IF NOT EXISTS produk(
            kode TEXT PRIMARY KEY, nama TEXT NOT NULL,
            harga INTEGER NOT NULL, stok INTEGER);
        CREATE TABLE IF NOT EXISTS barcode_alias(
            barcode TEXT PRIMARY KEY, kode TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS transaksi(
            id INTEGER PRIMARY KEY AUTOINCREMENT, no TEXT UNIQUE, waktu TEXT,
            total INTEGER, bayar INTEGER, kembali INTEGER,
            metode TEXT, kasir TEXT);
        CREATE TABLE IF NOT EXISTS item(
            id INTEGER PRIMARY KEY AUTOINCREMENT, trx_id INTEGER,
            kode TEXT, nama TEXT, harga INTEGER, qty INTEGER);
        CREATE TABLE IF NOT EXISTS log_laci(
            id INTEGER PRIMARY KEY AUTOINCREMENT, waktu TEXT,
            kasir TEXT, alasan TEXT);
        CREATE TABLE IF NOT EXISTS setting(k TEXT PRIMARY KEY, v TEXT);
        """)
        # migrasi: kolom tambahan produk (database lama tetap aman)
        ada = {r["name"] for r in c.execute("PRAGMA table_info(produk)")}
        for nama, tipe in (("harga_beli", "INTEGER"), ("fee_biro", "REAL"),
                           ("fee_marketing", "REAL"), ("supplier", "TEXT"),
                           ("kategori", "TEXT")):
            if nama not in ada:
                c.execute(f"ALTER TABLE produk ADD COLUMN {nama} {tipe}")
        ada = {r["name"] for r in c.execute("PRAGMA table_info(transaksi)")}
        for nama in ("marketing", "rombongan", "no_stiker"):
            if nama not in ada:
                c.execute(f"ALTER TABLE transaksi ADD COLUMN {nama} TEXT")
        # daftar rombongan per hari: kunci (tanggal, no); hari lain tetap tersimpan
        c.execute("CREATE TABLE IF NOT EXISTS stiker(tanggal TEXT NOT NULL, no TEXT NOT NULL, "
                  "rombongan TEXT NOT NULL, marketing TEXT DEFAULT '', PRIMARY KEY(tanggal, no))")
        if "tanggal" not in {r["name"] for r in c.execute("PRAGMA table_info(stiker)")}:
            # migrasi database lama (stiker tanpa tanggal): isinya dianggap daftar hari ini
            c.execute("ALTER TABLE stiker RENAME TO stiker_lama")
            c.execute("CREATE TABLE stiker(tanggal TEXT NOT NULL, no TEXT NOT NULL, "
                      "rombongan TEXT NOT NULL, marketing TEXT DEFAULT '', "
                      "PRIMARY KEY(tanggal, no))")
            c.execute("INSERT INTO stiker(tanggal,no,rombongan,marketing) "
                      "SELECT ?,no,rombongan,marketing FROM stiker_lama", (hari_ini(),))
            c.execute("DROP TABLE stiker_lama")
        ada_i = {r["name"] for r in c.execute("PRAGMA table_info(item)")}
        for nama in ("fee_biro", "fee_marketing"):  # persen saat barang terjual
            if nama not in ada_i:
                c.execute(f"ALTER TABLE item ADD COLUMN {nama} REAL")
        c.executescript("""
        CREATE TABLE IF NOT EXISTS retur(
            id INTEGER PRIMARY KEY AUTOINCREMENT, no TEXT UNIQUE, waktu TEXT, trx_no TEXT,
            metode TEXT, kasir TEXT, total INTEGER, alasan TEXT,
            no_stiker TEXT, rombongan TEXT, marketing TEXT);
        CREATE TABLE IF NOT EXISTS retur_item(
            id INTEGER PRIMARY KEY AUTOINCREMENT, retur_id INTEGER, item_id INTEGER,
            kode TEXT, nama TEXT, harga INTEGER, qty INTEGER,
            fee_biro REAL, fee_marketing REAL);
        """)
        for nama in ("diskon", "ppn"):
            if nama not in ada:
                c.execute(f"ALTER TABLE transaksi ADD COLUMN {nama} INTEGER DEFAULT 0")


def load_settings() -> dict:
    S = dict(DEFAULT_SETTING)
    with conn() as c:
        for r in c.execute("SELECT k, v FROM setting"):
            if r["k"] in S:
                S[r["k"]] = r["v"]
    return S


def save_settings(S: dict):
    with conn() as c:
        for k, v in S.items():
            c.execute("INSERT OR REPLACE INTO setting(k, v) VALUES(?, ?)", (k, str(v)))


def get_stok(kode):
    with conn() as c:
        r = c.execute("SELECT stok FROM produk WHERE kode=?", (kode,)).fetchone()
    return None if r is None else r["stok"]


def cari_produk(txt: str):
    with conn() as c:
        r = c.execute("SELECT * FROM produk WHERE kode=?", (txt,)).fetchone()
        if r:
            return [dict(r)]
        r = c.execute("SELECT p.* FROM barcode_alias a JOIN produk p ON p.kode=a.kode "
                      "WHERE a.barcode=?", (txt,)).fetchone()
        if r:
            return [dict(r)]
        rows = c.execute("SELECT * FROM produk WHERE nama LIKE ? ORDER BY nama LIMIT 30",
                         (f"%{txt}%",)).fetchall()
    return [dict(r) for r in rows]


MIN_SARAN_ANGKA, MIN_SARAN_HURUF = 4, 3  # jumlah karakter minimal sebelum dropdown muncul


def saran_produk(txt: str, batas: int = 12):
    """Cari sebagian: kode/barcode (nol di depan boleh dilewat) atau nama barang."""
    txt = txt.strip()
    if not txt:
        return []
    q = f"%{txt}%"
    with conn() as c:
        rows = c.execute(
            "SELECT * FROM produk WHERE kode LIKE ? OR nama LIKE ? OR kode IN "
            "(SELECT kode FROM barcode_alias WHERE barcode LIKE ?) "
            "ORDER BY (kode LIKE ?) DESC, nama LIMIT ?", (q, q, q, f"%{txt}", batas)).fetchall()
    return [dict(r) for r in rows]


def simpan_transaksi(cart, total, bayar, kembali, metode, kasir,
                     marketing="", rombongan="", no_stiker="", diskon=0, ppn=0):
    """Simpan transaksi + kurangi stok dalam satu transaksi database."""
    waktu = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with conn() as c:
        for it in cart:  # cek stok dulu
            r = c.execute("SELECT stok FROM produk WHERE kode=?", (it["kode"],)).fetchone()
            if r is not None and r["stok"] is not None and r["stok"] < it["qty"]:
                raise ValueError(f"Stok '{it['nama']}' tinggal {r['stok']}.")
        # nomor struk: J + bulan + tahun - urutan 6 digit, mis. J122026-000001
        # (urutan mulai lagi dari 000001 setiap ganti bulan)
        awal = f"J{waktu[5:7]}{waktu[:4]}"
        terakhir = c.execute("SELECT MAX(no) FROM transaksi WHERE no LIKE ?",
                             (awal + "-%",)).fetchone()[0]
        try:
            n = int(terakhir.split("-")[1]) + 1 if terakhir else 1
        except ValueError:
            n = 1
        no = f"{awal}-{n:06d}"
        cur = c.execute(
            "INSERT INTO transaksi(no,waktu,total,bayar,kembali,metode,kasir,"
            "marketing,rombongan,no_stiker,diskon,ppn) VALUES(?,?,?,?,?,?,?,?,?,?,?,?)",
            (no, waktu, total, bayar, kembali, metode, kasir, marketing, rombongan, no_stiker,
             diskon, ppn))
        tid = cur.lastrowid
        for it in cart:
            c.execute("INSERT INTO item(trx_id,kode,nama,harga,qty,fee_biro,fee_marketing) "
                      "VALUES(?,?,?,?,?,?,?)",
                      (tid, it["kode"], it["nama"], it["harga"], it["qty"],
                       it.get("fee_biro"), it.get("fee_marketing")))
            c.execute("UPDATE produk SET stok = stok - ? WHERE kode=? AND stok IS NOT NULL",
                      (it["qty"], it["kode"]))
    return dict(no=no, waktu=waktu, items=[dict(i) for i in cart], total=total,
                bayar=bayar, kembali=kembali, metode=metode, kasir=kasir,
                marketing=marketing, rombongan=rombongan, no_stiker=no_stiker,
                diskon=diskon, ppn=ppn)


def ambil_transaksi(no):
    with conn() as c:
        t = c.execute("SELECT * FROM transaksi WHERE no=?", (no,)).fetchone()
        if not t:
            return None
        items = [dict(r) for r in c.execute(
            "SELECT kode,nama,harga,qty FROM item WHERE trx_id=?", (t["id"],))]
    return dict(no=t["no"], waktu=t["waktu"], items=items, total=t["total"],
                bayar=t["bayar"], kembali=t["kembali"], metode=t["metode"],
                kasir=t["kasir"], marketing=t["marketing"] or "",
                rombongan=t["rombongan"] or "", no_stiker=t["no_stiker"] or "",
                diskon=t["diskon"] or 0, ppn=t["ppn"] or 0)


def daftar_marketing():
    with conn() as c:
        return [r[0] for r in c.execute(
            "SELECT marketing FROM transaksi WHERE COALESCE(marketing,'')<>'' UNION "
            "SELECT marketing FROM stiker WHERE COALESCE(marketing,'')<>'' ORDER BY 1")]


def catat_laci(kasir, alasan):
    with conn() as c:
        c.execute("INSERT INTO log_laci(waktu,kasir,alasan) VALUES(?,?,?)",
                  (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), kasir, alasan))


def ambil_laporan(tgl: str) -> dict:
    with conn() as c:
        trx = [dict(r) for r in c.execute(
            "SELECT * FROM transaksi WHERE substr(waktu,1,10)=? ORDER BY id", (tgl,))]
        per = [dict(r) for r in c.execute(
            "SELECT metode, COUNT(*) n, SUM(total) t FROM transaksi "
            "WHERE substr(waktu,1,10)=? GROUP BY metode ORDER BY t DESC", (tgl,))]
        top = [dict(r) for r in c.execute(
            "SELECT i.nama nama, SUM(i.qty) q, SUM(i.qty*i.harga) t FROM item i "
            "JOIN transaksi x ON x.id=i.trx_id WHERE substr(x.waktu,1,10)=? "
            "GROUP BY i.kode, i.nama ORDER BY q DESC LIMIT 10", (tgl,))]
        laci = c.execute("SELECT COUNT(*) FROM log_laci WHERE substr(waktu,1,10)=?",
                         (tgl,)).fetchone()[0]
        retur = [dict(r) for r in c.execute(
            "SELECT * FROM retur WHERE substr(waktu,1,10)=? ORDER BY id", (tgl,))]
    return dict(tgl=tgl, trx=trx, per=per, top=top, laci=laci, retur=retur,
                retur_total=sum(r["total"] for r in retur),
                retur_tunai=sum(r["total"] for r in retur if r["metode"] == "Tunai"),
                omzet=sum(t["total"] for t in trx))


# ---------------------------------------------------------------- printer
def kirim_raw(data: bytes, nama_printer: str = ""):
    if win32print is None:
        raise RuntimeError("Cetak hanya tersedia di Windows (pywin32 belum terpasang).")
    nama = nama_printer or win32print.GetDefaultPrinter()
    h = win32print.OpenPrinter(nama)
    try:
        win32print.StartDocPrinter(h, 1, ("Struk", None, "RAW"))
        win32print.StartPagePrinter(h)
        win32print.WritePrinter(h, data)
        win32print.EndPagePrinter(h)
        win32print.EndDocPrinter(h)
    finally:
        win32print.ClosePrinter(h)


def daftar_printer():
    if win32print is None:
        return []
    return [p[2] for p in win32print.EnumPrinters(2)]


def buat_struk(d: dict, S: dict, buka_laci: bool) -> bytes:
    L = int(S["lebar"])
    garis = "-" * L + "\n"
    out = INIT + (perintah_laci(S) if buka_laci else b"")
    out += TENGAH + TEBAL_ON + teks(S["nama_toko"] + "\n") + TEBAL_OFF
    out += teks(S["alamat"] + "\n") + KIRI + teks(garis)

    def kv(k, v):
        return b"".join(teks(ln + "\n") for ln in textwrap.wrap(f"{k:<9}: {v}", L))

    out += kv("No", d["no"])
    out += kv("Waktu", f"{d['waktu'][8:10]}/{d['waktu'][5:7]}/{d['waktu'][:4]} {d['waktu'][11:16]}")
    out += kv("Kasir", d["kasir"])
    for label, key in (("Marketing", "marketing"), ("Rombongan", "rombongan"),
                       ("No Stiker", "no_stiker")):
        if d.get(key):
            out += kv(label, d[key])
    out += teks(garis)
    for it in d["items"]:
        for ln in textwrap.wrap(nama_item(it, S), L) or [""]:
            out += teks(ln + "\n")
        out += teks(baris(f"  {it['qty']} x {num(it['harga'])}", num(it["qty"] * it["harga"]), L))
    out += teks(garis)
    if d.get("diskon") or d.get("ppn"):
        sub = d["total"] + d.get("diskon", 0) - d.get("ppn", 0)
        out += teks(baris("Sub total", rp(sub), L))
        if d.get("diskon"):
            out += teks(baris("Diskon", "-" + rp(d["diskon"]), L))
        if d.get("ppn"):
            out += teks(baris(f"PPN {PPN_PERSEN}%", rp(d["ppn"]), L))
    out += TEBAL_ON + teks(baris("TOTAL", rp(d["total"]), L)) + TEBAL_OFF
    out += teks(baris(d["metode"], rp(d["bayar"]), L))
    if d["metode"] == "Tunai":
        out += TEBAL_ON + teks(baris("Kembali", rp(d["kembali"]), L)) + TEBAL_OFF
    out += teks(garis) + TENGAH
    for k in ("pesan1", "pesan2", "pesan3"):
        for ln in textwrap.wrap(S[k][:35], L):
            out += teks(ln + "\n")
    out += KIRI + potong(S)
    return out


def teks_laporan(lap: dict, S: dict, L: int) -> str:
    g = "-" * L + "\n"
    s = f"LAPORAN {lap['tgl']}\n{S['nama_toko']}\n" + g
    s += baris("Jumlah transaksi", str(len(lap["trx"])), L)
    s += baris("Total penjualan", rp(lap["omzet"]), L)
    if lap.get("retur"):
        s += baris(f"Retur ({len(lap['retur'])}x)", "-" + rp(lap["retur_total"]), L)
        s += baris("Penjualan bersih", rp(lap["omzet"] - lap["retur_total"]), L)
    s += g
    s += "Per metode bayar:\n"
    tunai = 0
    for p in lap["per"]:
        s += baris(f" {p['metode']} ({p['n']}x)", rp(p["t"]), L)
        if p["metode"] == "Tunai":
            tunai = p["t"]
    s += g + baris("Tunai masuk laci", rp(tunai - lap.get("retur_tunai", 0)), L)
    s += baris("Laci dibuka manual", f"{lap['laci']}x", L) + g
    s += "Barang terlaris:\n"
    for t in lap["top"]:
        nm = t["nama"][: max(8, L - 10)]
        s += baris(f" {nm}", f"{t['q']}x", L)
    if not lap["top"]:
        s += " -\n"
    return s


# ---------------------------------------------------------------- aplikasi
# ------------------------------------------------------- stiker / rombongan
def daftar_stiker(tgl: str = None):
    """Daftar rombongan pada satu hari (default hari ini); hari lain tidak tampil."""
    with conn() as c:
        return [dict(r) for r in c.execute(
            "SELECT * FROM stiker WHERE tanggal=? ORDER BY length(no), no", (tgl or hari_ini(),))]


def daftar_stiker_semua():
    """Semua rombongan dari seluruh hari (untuk pilihan filter laporan)."""
    with conn() as c:
        return [dict(r) for r in c.execute(
            "SELECT DISTINCT no, rombongan FROM stiker ORDER BY length(no), no, rombongan")]


def ambil_stiker(no: str, tgl: str = None):
    with conn() as c:
        r = c.execute("SELECT * FROM stiker WHERE tanggal=? AND no=?",
                      (tgl or hari_ini(), no)).fetchone()
    return dict(r) if r else None


def simpan_stiker(no: str, rombongan: str, marketing: str = ""):
    with conn() as c:
        c.execute("INSERT INTO stiker(tanggal,no,rombongan,marketing) VALUES(?,?,?,?) "
                  "ON CONFLICT(tanggal,no) DO UPDATE SET rombongan=excluded.rombongan, "
                  "marketing=excluded.marketing", (hari_ini(), no, rombongan, marketing))


def hapus_stiker(no: str):
    with conn() as c:
        c.execute("DELETE FROM stiker WHERE tanggal=? AND no=?", (hari_ini(), no))


def fmt_persen(v) -> str:
    """10.0 -> '10' ; 2.5 -> '2,5' ; None -> ''"""
    return "" if v is None else f"{float(v):g}".replace(".", ",")


# ------------------------------------------------------------------ retur
def no_struk_penuh(txt: str) -> str:
    """'J122026-000001' dipakai apa adanya; '1' / '000001' = nomor urut bulan ini."""
    txt = txt.strip().upper()
    if txt.isdigit():
        now = datetime.now()
        return f"J{now.month:02d}{now.year}-{int(txt):06d}"
    return txt


def ambil_untuk_retur(no: str):
    with conn() as c:
        t = c.execute("SELECT * FROM transaksi WHERE no=?", (no,)).fetchone()
        if not t:
            return None
        items = [dict(r) for r in c.execute(
            "SELECT i.id, i.kode, i.nama, i.harga, i.qty AS jual, i.fee_biro, i.fee_marketing, "
            "COALESCE((SELECT SUM(ri.qty) FROM retur_item ri WHERE ri.item_id=i.id),0) AS sudah "
            "FROM item i WHERE i.trx_id=? ORDER BY i.id", (t["id"],))]
    return dict(trx=dict(t), items=items)


def simpan_retur(trx: dict, items: list, total: int, alasan: str, kasir: str,
                 ke_stok: bool) -> dict:
    """items: [{id,kode,nama,harga,qty,fee_biro,fee_marketing}] - qty = jumlah yang diretur."""
    waktu = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with conn() as c:
        for it in items:  # cek ulang batas retur
            r = c.execute(
                "SELECT i.qty - COALESCE((SELECT SUM(qty) FROM retur_item WHERE item_id=i.id),0) "
                "AS sisa FROM item i WHERE i.id=?", (it["id"],)).fetchone()
            if r is None or it["qty"] > r["sisa"]:
                raise ValueError(f"Retur '{it['nama']}' melebihi jumlah yang bisa diretur.")
        awal = f"R{waktu[5:7]}{waktu[:4]}"
        terakhir = c.execute("SELECT MAX(no) FROM retur WHERE no LIKE ?",
                             (awal + "-%",)).fetchone()[0]
        try:
            n = int(terakhir.split("-")[1]) + 1 if terakhir else 1
        except ValueError:
            n = 1
        no = f"{awal}-{n:06d}"
        cur = c.execute(
            "INSERT INTO retur(no,waktu,trx_no,metode,kasir,total,alasan,no_stiker,rombongan,"
            "marketing) VALUES(?,?,?,?,?,?,?,?,?,?)",
            (no, waktu, trx["no"], trx["metode"], kasir, total, alasan,
             trx.get("no_stiker") or "", trx.get("rombongan") or "", trx.get("marketing") or ""))
        rid = cur.lastrowid
        for it in items:
            c.execute("INSERT INTO retur_item(retur_id,item_id,kode,nama,harga,qty,fee_biro,"
                      "fee_marketing) VALUES(?,?,?,?,?,?,?,?)",
                      (rid, it["id"], it["kode"], it["nama"], it["harga"], it["qty"],
                       it.get("fee_biro"), it.get("fee_marketing")))
            if ke_stok:
                c.execute("UPDATE produk SET stok = stok + ? WHERE kode=? AND stok IS NOT NULL",
                          (it["qty"], it["kode"]))
    return dict(no=no, waktu=waktu, trx_no=trx["no"], metode=trx["metode"], kasir=kasir,
                total=total, alasan=alasan, items=[dict(i) for i in items])


def buat_struk_retur(d: dict, S: dict, buka_laci: bool) -> bytes:
    L = int(S["lebar"])
    garis = "-" * L + "\n"
    out = INIT + (perintah_laci(S) if buka_laci else b"")
    out += TENGAH + TEBAL_ON + teks(S["nama_toko"] + "\n") + teks("NOTA RETUR\n") + TEBAL_OFF
    out += KIRI + teks(garis)
    for k, v in (("No", d["no"]), ("Waktu", f"{d['waktu'][8:10]}/{d['waktu'][5:7]}/"
                                            f"{d['waktu'][:4]} {d['waktu'][11:16]}"),
                 ("Ref struk", d["trx_no"]), ("Kasir", d["kasir"])):
        out += b"".join(teks(ln + "\n") for ln in textwrap.wrap(f"{k:<9}: {v}", L))
    if d.get("alasan"):
        out += b"".join(teks(ln + "\n") for ln in textwrap.wrap(f"Alasan   : {d['alasan']}", L))
    out += teks(garis)
    for it in d["items"]:
        for ln in textwrap.wrap(nama_item(it, S), L) or [""]:
            out += teks(ln + "\n")
        out += teks(baris(f"  {it['qty']} x {num(it['harga'])}", num(it["qty"] * it["harga"]), L))
    out += teks(garis)
    out += TEBAL_ON + teks(baris("TOTAL RETUR", rp(d["total"]), L)) + TEBAL_OFF
    out += teks(baris("Dikembalikan", d["metode"], L))
    out += teks(garis) + KIRI + potong(S)
    return out


# ------------------------------------------------------------ data laporan fee
def _bulat(x: float) -> int:
    return int(x + 0.5)


def data_biro(dari: str, sampai: str, stiker: str = None) -> list:
    """Belanja per rombongan (stiker), dikelompokkan per persen bonus barang.
    Persen dibaca dari data barang SAAT LAPORAN dibuat (berlaku juga untuk penjualan lama);
    bila barang sudah dihapus, dipakai persen yang tercatat saat terjual.
    Retur barang ikut mengurangi (dihitung di tanggal retur)."""
    sql = ("SELECT stiker, MAX(rombongan) AS rombongan, nama, persen, SUM(qty) AS qty, "
           "SUM(belanja) AS belanja FROM ("
           "SELECT x.no_stiker AS stiker, x.rombongan AS rombongan, i.kode AS kode, i.nama AS nama, "
           "CASE WHEN p.kode IS NOT NULL THEN COALESCE(p.fee_biro, 0) "
           "ELSE COALESCE(i.fee_biro, 0) END AS persen, i.qty AS qty, "
           "i.qty*i.harga AS belanja, substr(x.waktu,1,10) AS tgl "
           "FROM item i JOIN transaksi x ON x.id=i.trx_id LEFT JOIN produk p ON p.kode=i.kode "
           "UNION ALL "
           "SELECT r.no_stiker, r.rombongan, ri.kode, ri.nama, "
           "CASE WHEN p.kode IS NOT NULL THEN COALESCE(p.fee_biro, 0) "
           "ELSE COALESCE(ri.fee_biro, 0) END, -ri.qty, -ri.qty*ri.harga, substr(r.waktu,1,10) "
           "FROM retur_item ri JOIN retur r ON r.id=ri.retur_id "
           "LEFT JOIN produk p ON p.kode=ri.kode) "
           "WHERE tgl BETWEEN ? AND ? AND COALESCE(stiker,'')<>'' ")
    par = [dari, sampai]
    if stiker:
        sql += "AND stiker=? "
        par.append(stiker)
    sql += "GROUP BY stiker, kode, nama, persen HAVING qty<>0 OR belanja<>0 ORDER BY stiker"
    with conn() as c:
        rows = [dict(r) for r in c.execute(sql, par)]
    master = {s["no"]: s["rombongan"] for s in daftar_stiker()}  # hanya cadangan (hari ini)
    hasil = {}
    for r in rows:
        h = hasil.setdefault(r["stiker"], dict(
            stiker=r["stiker"], rombongan=r["rombongan"] or master.get(r["stiker"]) or "",
            grup={}, belanja=0, bonus=0))
        bonus = _bulat(r["belanja"] * r["persen"] / 100.0)
        g = h["grup"].setdefault(r["persen"], dict(persen=r["persen"], items=[],
                                                   qty=0, belanja=0, bonus=0))
        g["items"].append(dict(nama=r["nama"], qty=r["qty"], belanja=r["belanja"], bonus=bonus))
        for obj in (g, h):
            obj["belanja"] += r["belanja"]
            obj["bonus"] += bonus
        g["qty"] += r["qty"]
    out = []
    for h in sorted(hasil.values(), key=lambda z: (len(z["stiker"]), z["stiker"])):
        h["grup"] = sorted(h["grup"].values(), key=lambda g: -g["persen"])
        for g in h["grup"]:
            g["items"].sort(key=lambda it: it["nama"])
        out.append(h)
    return out


def data_marketing(dari: str, sampai: str, marketing: str = None) -> list:
    """Fee marketing per marketing -> per rombongan -> per persen fee barang.
    Fee = belanja x persen fee barang (barang tanpa fee sendiri memakai fee standar Pengaturan).
    Persen dibaca dari data barang saat laporan dibuat (berlaku juga untuk penjualan lama).
    Retur ikut mengurangi."""
    standar = _persen(load_settings().get("fee_marketing")) or 0.0
    sql = ("SELECT marketing, rombongan, persen, SUM(belanja) AS belanja, "
           "SUM(belanja*persen/100.0) AS fee FROM ("
           "SELECT x.marketing AS marketing, COALESCE(x.rombongan,'') AS rombongan, "
           "i.qty*i.harga AS belanja, "
           "CASE WHEN p.kode IS NOT NULL THEN COALESCE(p.fee_marketing, ?) "
           "ELSE COALESCE(i.fee_marketing, ?) END AS persen, substr(x.waktu,1,10) AS tgl "
           "FROM item i JOIN transaksi x ON x.id=i.trx_id LEFT JOIN produk p ON p.kode=i.kode "
           "UNION ALL "
           "SELECT r.marketing, COALESCE(r.rombongan,''), -ri.qty*ri.harga, "
           "CASE WHEN p.kode IS NOT NULL THEN COALESCE(p.fee_marketing, ?) "
           "ELSE COALESCE(ri.fee_marketing, ?) END, substr(r.waktu,1,10) "
           "FROM retur_item ri JOIN retur r ON r.id=ri.retur_id "
           "LEFT JOIN produk p ON p.kode=ri.kode) "
           "WHERE tgl BETWEEN ? AND ? AND COALESCE(marketing,'')<>'' ")
    par = [standar, standar, standar, standar, dari, sampai]
    if marketing:
        sql += "AND marketing=? "
        par.append(marketing)
    sql += "GROUP BY marketing, rombongan, persen ORDER BY marketing, rombongan, persen DESC"
    with conn() as c:
        rows = [dict(r) for r in c.execute(sql, par)]
        trx = {(r["marketing"], r["rombongan"]): r["n"] for r in c.execute(
            "SELECT marketing, COALESCE(rombongan,'') AS rombongan, COUNT(*) AS n FROM transaksi "
            "WHERE substr(waktu,1,10) BETWEEN ? AND ? GROUP BY marketing, rombongan",
            (dari, sampai))}
    hasil = {}
    for r in rows:
        m = hasil.setdefault(r["marketing"], dict(marketing=r["marketing"], baris=[],
                                                  trx=0, belanja=0, fee=0))
        if not m["baris"] or m["baris"][-1]["rombongan"] != r["rombongan"]:
            n = trx.get((r["marketing"], r["rombongan"]), 0)
            m["baris"].append(dict(rombongan=r["rombongan"], trx=n, belanja=0, fee=0, grup=[]))
            m["trx"] += n
        rb = m["baris"][-1]
        g = dict(persen=r["persen"], belanja=r["belanja"], fee=_bulat(r["fee"]))
        rb["grup"].append(g)
        for obj in (rb, m):
            obj["belanja"] += g["belanja"]
            obj["fee"] += g["fee"]
    return list(hasil.values())


# ------------------------------------------------------------ penulis PDF mini
# Tanpa library tambahan: PDF A4 berisi teks & garis (font Helvetica bawaan PDF).
_W_REG = [278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556, 1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556, 333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556, 556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584]
_W_BOLD = [278, 333, 474, 556, 556, 889, 722, 238, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 333, 333, 584, 584, 584, 611, 975, 722, 722, 722, 722, 667, 611, 778, 722, 278, 556, 722, 611, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 333, 278, 333, 584, 556, 333, 556, 611, 556, 611, 556, 333, 611, 611, 278, 278, 556, 278, 889, 611, 611, 611, 611, 389, 556, 333, 611, 556, 778, 556, 556, 500, 389, 280, 389, 584]


def _lebar(s: str, size: float, bold: bool = False) -> float:
    t = _W_BOLD if bold else _W_REG
    return sum(t[ord(ch) - 32] if 32 <= ord(ch) <= 126 else 556 for ch in s) * size / 1000.0


def _potong(s: str, lebar: float, size: float, bold: bool = False) -> str:
    if _lebar(s, size, bold) <= lebar:
        return s
    while s and _lebar(s + "...", size, bold) > lebar:
        s = s[:-1]
    return s + "..."


def _pdf_teks(s: str) -> bytes:
    b = s.encode("cp1252", "replace")
    return b.replace(b"\\", b"\\\\").replace(b"(", b"\\(").replace(b")", b"\\)")


class PdfLaporan:
    W, H, M = 595.28, 841.89, 40.0

    def __init__(self, nama_toko: str, judul: str, periode: str):
        self.toko, self.judul, self.periode = nama_toko, judul, periode
        self.halaman = []
        self.baru()

    def baru(self):
        self.ops = []
        self.halaman.append(self.ops)
        self.teks(self.M, self.H - self.M - 10, self.toko, 13, True)
        self.teks(self.M, self.H - self.M - 27, self.judul, 11, True)
        self.teks(self.M, self.H - self.M - 40, self.periode, 9)
        self.garis(self.H - self.M - 48, w=1.2)
        self.y = self.H - self.M - 66

    def teks(self, x, y, s, size=9, bold=False, align="l"):
        w = _lebar(s, size, bold)
        if align == "r":
            x -= w
        elif align == "c":
            x -= w / 2
        self.ops.append(b"BT /F%d %.1f Tf %.2f %.2f Td (" % (2 if bold else 1, size, x, y)
                        + _pdf_teks(s) + b") Tj ET")

    def garis(self, y, w=0.5, abu=0.0):
        self.ops.append(b"%.2f G %.2f w %.2f %.2f m %.2f %.2f l S"
                        % (abu, w, self.M, y, self.W - self.M, y))

    def blok(self, y_bawah, tinggi, abu=0.92):
        self.ops.append(b"%.2f g %.2f %.2f %.2f %.2f re f 0 g"
                        % (abu, self.M, y_bawah, self.W - 2 * self.M, tinggi))

    def ruang(self, tinggi, ulang=None):
        if self.y - tinggi < self.M + 30:
            self.baru()
            if ulang:
                ulang()

    def baris(self, kolom, nilai, bold=False, size=9, tinggi=15, abu=None, ulang=None):
        """kolom = [(x, lebar, 'l'|'r')], nilai = teks tiap kolom."""
        self.ruang(tinggi, ulang)
        if abu is not None:
            self.blok(self.y - 4, tinggi, abu)
        for (x, w, a), v in zip(kolom, nilai):
            v = _potong(str(v), w - 2, size, bold)
            self.teks(x + (w if a == "r" else 0), self.y, v, size, bold, a)
        self.y -= tinggi

    def simpan(self, path: str):
        import zlib
        n = len(self.halaman)
        wkt = datetime.now().strftime("%d/%m/%Y %H:%M")
        for i, ops in enumerate(self.halaman, 1):
            self.ops = ops
            self.garis(self.M + 6)
            self.teks(self.M, self.M - 6, f"Dicetak {wkt}", 8)
            self.teks(self.W - self.M, self.M - 6, f"Halaman {i} / {n}", 8, False, "r")
        objs = [b"<< /Type /Catalog /Pages 2 0 R >>", None,
                b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
                b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>"]
        kids = []
        for ops in self.halaman:
            data = zlib.compress(b"\n".join(ops))
            objs.append(b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 %.2f %.2f] "
                        b"/Resources << /Font << /F1 3 0 R /F2 4 0 R >> >> /Contents %d 0 R >>"
                        % (self.W, self.H, len(objs) + 2))
            kids.append(len(objs))
            objs.append(b"<< /Length %d /Filter /FlateDecode >>\nstream\n" % len(data)
                        + data + b"\nendstream")
        objs[1] = (b"<< /Type /Pages /Count %d /Kids [" % n
                   + b" ".join(b"%d 0 R" % k for k in kids) + b"] >>")
        out = bytearray(b"%PDF-1.4\n")
        pos = []
        for i, o in enumerate(objs, 1):
            pos.append(len(out))
            out += b"%d 0 obj\n" % i + o + b"\nendobj\n"
        xref = len(out)
        out += b"xref\n0 %d\n0000000000 65535 f \n" % (len(objs) + 1)
        for p_ in pos:
            out += b"%010d 00000 n \n" % p_
        out += (b"trailer\n<< /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF\n"
                % (len(objs) + 1, xref))
        with open(path, "wb") as f:
            f.write(out)


def _tgl_id(iso: str) -> str:
    return f"{iso[8:10]}/{iso[5:7]}/{iso[:4]}"


def pdf_biro(dari: str, sampai: str, stiker: str, S: dict, path: str) -> bool:
    data = data_biro(dari, sampai, stiker or None)
    if not data:
        return False
    sub = f"Periode {_tgl_id(dari)} s/d {_tgl_id(sampai)}"
    if stiker:
        sub += f"   |   Rombongan {data[0]['rombongan']}"
    # nomor unik acak (6 digit, tidak ada yang kembar) menggantikan nomor stiker di laporan
    for h, kode in zip(data, random.sample(range(100000, 1000000), len(data))):
        h["kode"] = str(kode)
    pdf = PdfLaporan(S["nama_toko"], "LAPORAN BONUS BIRO (per persen barang)", sub)
    K = [(40, 22, "l"), (66, 252, "l"), (322, 44, "r"), (370, 90, "r"), (464, 91, "r")]
    if len(data) > 1:  # halaman ringkasan semua rombongan
        K2 = [(40, 22, "l"), (66, 50, "l"), (120, 246, "l"), (370, 90, "r"), (464, 91, "r")]
        pdf.teks(40, pdf.y, "RINGKASAN SEMUA ROMBONGAN", 10, True)
        pdf.y -= 18
        kepala = lambda: pdf.baris(K2, ["No", "No. Unik", "Rombongan", "Belanja", "Bonus"],
                                   True, abu=0.85, ulang=None)
        kepala()
        for n, h in enumerate(data, 1):
            pdf.baris(K2, [n, h["kode"], h["rombongan"], num(h["belanja"]), num(h["bonus"])],
                      ulang=kepala)
        pdf.garis(pdf.y + 10)
        pdf.baris(K2, ["", "", "TOTAL", num(sum(h["belanja"] for h in data)),
                       num(sum(h["bonus"] for h in data))], True, 10, 18)
        pdf.baru()
    for h in data:
        judul = f"NO. {h['kode']}  -  {h['rombongan']}"
        pdf.blok(pdf.y - 6, 20, 0.80)
        pdf.teks(44, pdf.y, judul, 11, True)
        pdf.y -= 26
        for g in h["grup"]:
            pers = fmt_persen(g["persen"]) or "0"
            pdf.ruang(60)
            pdf.teks(40, pdf.y, f"Barang dengan bonus {pers}%", 10, True)
            pdf.y -= 16
            kepala = lambda: pdf.baris(K, ["No", "Barang", "Qty", "Belanja", f"Bonus {pers}%"],
                                       True, abu=0.88)
            kepala()
            for n, it in enumerate(g["items"], 1):
                pdf.baris(K, [n, it["nama"], it["qty"], num(it["belanja"]), num(it["bonus"])],
                          ulang=kepala)
            pdf.garis(pdf.y + 10)
            pdf.baris(K, ["", f"Subtotal {pers}%", g["qty"], num(g["belanja"]),
                          num(g["bonus"])], True, 9, 18)
            pdf.y -= 6
        pdf.ruang(50)
        pdf.garis(pdf.y + 12, w=1.2)
        pdf.teks(370, pdf.y, "TOTAL BELANJA", 10, True, "r")
        pdf.teks(555, pdf.y, rp(h["belanja"]), 10, True, "r")
        pdf.y -= 16
        pdf.teks(370, pdf.y, "TOTAL BONUS BIRO", 11, True, "r")
        pdf.teks(555, pdf.y, rp(h["bonus"]), 11, True, "r")
        if h is not data[-1]:
            pdf.baru()
    pdf.simpan(path)
    return True


def pdf_marketing(dari: str, sampai: str, marketing: str, S: dict, path: str) -> bool:
    data = data_marketing(dari, sampai, marketing or None)
    if not data:
        return False
    sub = f"Periode {_tgl_id(dari)} s/d {_tgl_id(sampai)}"
    pdf = PdfLaporan(S["nama_toko"], "LAPORAN FEE MARKETING", sub)
    K = [(40, 22, "l"), (66, 224, "l"), (294, 36, "r"), (334, 86, "r"),
         (424, 40, "r"), (468, 87, "r")]
    if len(data) > 1:
        pdf.teks(40, pdf.y, "RINGKASAN SEMUA MARKETING", 10, True)
        pdf.y -= 18
        K2 = [(40, 22, "l"), (66, 224, "l"), (294, 36, "r"), (334, 86, "r"), (468, 87, "r")]
        kepala = lambda: pdf.baris(K2, ["No", "Marketing", "Trx", "Belanja", "Fee"], True, abu=0.85)
        kepala()
        for n, m in enumerate(data, 1):
            pdf.baris(K2, [n, m["marketing"], m["trx"], num(m["belanja"]), num(m["fee"])],
                      ulang=kepala)
        pdf.garis(pdf.y + 10)
        pdf.baris(K2, ["", "TOTAL", sum(m["trx"] for m in data),
                       num(sum(m["belanja"] for m in data)),
                       num(sum(m["fee"] for m in data))], True, 10, 18)
        pdf.baru()
    for m in data:
        pdf.blok(pdf.y - 6, 20, 0.80)
        pdf.teks(44, pdf.y, f"MARKETING: {m['marketing']}", 11, True)
        pdf.y -= 26
        kepala = lambda: pdf.baris(K, ["No", "Rombongan", "Trx", "Belanja", "%", "Fee"],
                                   True, abu=0.88)
        kepala()
        for n, r in enumerate(m["baris"], 1):
            banyak = len(r["grup"]) > 1
            pdf.ruang(15 * (1 + (len(r["grup"]) if banyak else 0)), kepala)
            pers = "" if banyak else (fmt_persen(r["grup"][0]["persen"]) or "0") + "%"
            pdf.baris(K, [n, r["rombongan"] or "-", r["trx"], num(r["belanja"]), pers,
                          num(r["fee"])], bold=banyak, ulang=kepala)
            if banyak:  # ada barang dengan fee berbeda: rincian belanja x persen
                for g in r["grup"]:
                    pdf.baris(K, ["", "      barang fee " + (fmt_persen(g["persen"]) or "0") + "%",
                                  "", num(g["belanja"]), (fmt_persen(g["persen"]) or "0") + "%",
                                  num(g["fee"])], size=8, tinggi=13, ulang=kepala)
        pdf.garis(pdf.y + 10, w=1.2)
        pdf.ruang(40)
        pdf.teks(420, pdf.y, "TOTAL BELANJA", 10, True, "r")
        pdf.teks(555, pdf.y, rp(m["belanja"]), 10, True, "r")
        pdf.y -= 16
        pdf.teks(420, pdf.y, "TOTAL FEE MARKETING", 11, True, "r")
        pdf.teks(555, pdf.y, rp(m["fee"]), 11, True, "r")
        if m is not data[-1]:
            pdf.baru()
    pdf.simpan(path)
    return True


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        init_db()
        self.S = load_settings()
        self.cart = []
        self.last = None
        self.lap = None
        self.title("Kasir Pro")
        self.geometry("1000x660")
        self.tema_gelap()

        mb = tk.Menu(self, bg=PANEL, fg=FG, activebackground=AKSEN, activeforeground="#000000")
        mf = tk.Menu(mb, tearoff=0, bg=PANEL, fg=FG, activebackground=AKSEN,
                     activeforeground="#000000")
        mf.add_command(label="Input Rombongan   (F3)", command=self.input_rombongan)
        mf.add_command(label="Retur Barang   (F4)", command=self.retur_barang)
        mf.add_command(label="Laporan", command=lambda: self.buka_jendela(self.t_lap))
        mf.add_command(label="Pengaturan", command=lambda: self.buka_jendela(self.t_set))
        mf.add_separator()
        mf.add_command(label="Buka Laci (manual, isi alasan)", command=self.laci_manual)
        mf.add_command(label="Buka Laci Otomatis   (F12)", command=self.laci_otomatis)
        mf.add_separator()
        mf.add_command(label="Impor Data Barang (CSV)...", command=self.impor_csv)
        mf.add_separator()
        mf.add_command(label="Keluar", command=self.destroy)
        mb.add_cascade(label="File", menu=mf)
        self.config(menu=mb)

        hdr = tk.Frame(self, bg="#ffffff")  # logo berwarna di atas pita putih
        hdr.pack(fill="x")
        try:
            self.img_logo = tk.PhotoImage(data=LOGO_UI_B64)
            tk.Label(hdr, image=self.img_logo, bg="#ffffff").pack(side="left", padx=12, pady=4)
        except tk.TclError:
            tk.Label(hdr, text=self.S["nama_toko"], bg="#ffffff", fg="#000000",
                     font=("Segoe UI", 18, "bold")).pack(side="left", padx=12, pady=8)
        tk.Frame(self, bg=AKSEN, height=3).pack(fill="x")

        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True)
        self.t_kasir, self.t_produk = ttk.Frame(nb), ttk.Frame(nb)
        self.t_lap = self._buat_jendela("Laporan", 900, 680)
        self.t_set = self._buat_jendela("Pengaturan", 640, 580)
        for f, n in ((self.t_kasir, "Kasir"), (self.t_produk, "Produk")):
            nb.add(f, text=f"  {n}  ")
        self.build_kasir()
        self.build_produk()
        self.build_laporan()
        self.build_setting()
        self.bind("<F2>", lambda e: self.e_kode.focus_set())
        self.bind("<F3>", lambda e: self.input_rombongan())
        self.bind("<F4>", lambda e: self.retur_barang())
        self.bind("<F12>", lambda e: (self.laci_otomatis(), "break")[1])
        self.bind("<F10>", lambda e: (self.bayar(), "break")[1])  # "break": cegah F10 buka menu Windows
        self.e_kode.focus_set()

    def tema_gelap(self):
        self.configure(bg=BG)
        st = ttk.Style(self)
        st.theme_use("clam")
        st.configure(".", background=BG, foreground=FG, fieldbackground=ENTRY,
                     bordercolor="#333333", lightcolor=PANEL, darkcolor=PANEL,
                     troughcolor=PANEL, insertcolor=FG, selectbackground=AKSEN,
                     selectforeground="#000000", font=("Segoe UI", 10))
        st.configure("TLabelframe", background=BG, bordercolor="#333333")
        st.configure("TLabelframe.Label", background=BG, foreground=AKSEN)
        st.configure("TNotebook", background=BG, borderwidth=0)
        st.configure("TNotebook.Tab", background=PANEL, foreground=FG, padding=(14, 6))
        st.map("TNotebook.Tab", background=[("selected", AKSEN)],
               foreground=[("selected", "#000000")])
        st.configure("TButton", background="#2e2e2e", foreground=FG, bordercolor="#444444",
                     padding=6)
        st.map("TButton", background=[("pressed", "#555555"), ("active", "#3d3d3d")],
               foreground=[("disabled", MUTED)])
        st.configure("Aksen.TButton", background=AKSEN, foreground="#000000",
                     font=("Segoe UI", 12, "bold"))
        st.map("Aksen.TButton", background=[("pressed", "#c96a22"), ("active", "#ff9a52")])
        st.configure("TEntry", fieldbackground=ENTRY, foreground=FG, insertcolor=FG)
        st.map("TEntry", fieldbackground=[("disabled", "#1a1a1a")],
               foreground=[("disabled", MUTED)])
        st.configure("TCombobox", fieldbackground=ENTRY, background="#2e2e2e",
                     foreground=FG, arrowcolor=FG, insertcolor=FG)
        st.map("TCombobox", fieldbackground=[("readonly", ENTRY)],
               foreground=[("readonly", FG)], selectbackground=[("readonly", ENTRY)],
               selectforeground=[("readonly", FG)])
        st.configure("TSpinbox", fieldbackground=ENTRY, foreground=FG, arrowcolor=FG)
        st.map("TCheckbutton", background=[("active", BG)],
               indicatorcolor=[("selected", AKSEN), ("!selected", ENTRY)])
        st.configure("Treeview", background=PANEL, fieldbackground=PANEL, foreground=FG,
                     rowheight=28, font=("Segoe UI", 11), bordercolor="#333333")
        st.map("Treeview", background=[("selected", AKSEN)],
               foreground=[("selected", "#000000")])
        st.configure("Treeview.Heading", background="#2a2a2a", foreground=FG,
                     font=("Segoe UI", 10, "bold"))
        st.map("Treeview.Heading", background=[("active", "#3a3a3a")])
        st.configure("TScrollbar", background="#333333", troughcolor=PANEL,
                     arrowcolor=FG, bordercolor=BG)
        st.map("TScrollbar", background=[("disabled", PANEL), ("pressed", "#777777"),
                                         ("active", "#666666"), ("!disabled", "#4a4a4a")],
               arrowcolor=[("disabled", MUTED)])
        self.option_add("*TCombobox*Listbox.background", ENTRY)
        self.option_add("*TCombobox*Listbox.foreground", FG)
        self.option_add("*TCombobox*Listbox.selectBackground", AKSEN)
        self.option_add("*TCombobox*Listbox.selectForeground", "#000000")

    # ------------------------------------------------------------ KASIR
    def build_kasir(self):
        f = self.t_kasir
        f.columnconfigure(0, weight=3)
        f.columnconfigure(1, weight=1)
        f.rowconfigure(1, weight=1)

        top = ttk.Frame(f)
        top.grid(row=0, column=0, sticky="ew", padx=8, pady=8)
        ttk.Label(top, text="Scan barcode / ketik kode atau nama barang   "
                            "(jumlah: 3*kode)   [F2]").pack(anchor="w")
        self.v_kode = tk.StringVar()
        self.e_kode = ttk.Entry(top, textvariable=self.v_kode, font=("Segoe UI", 15))
        self.e_kode.pack(fill="x")
        self.e_kode.bind("<Return>", self.tambah)
        self.saran, self._saran_job = [], None
        self.lb_saran = tk.Listbox(f, font=("Segoe UI", 12), bg=PANEL, fg=FG,
                                   selectbackground=AKSEN, selectforeground="#000000",
                                   highlightthickness=1, highlightbackground=AKSEN,
                                   relief="flat", activestyle="none", exportselection=False)
        self.v_kode.trace_add("write", self._jadwal_saran)
        self.e_kode.bind("<Down>", lambda e: self._gerak_saran(1))
        self.e_kode.bind("<Up>", lambda e: self._gerak_saran(-1))
        self.e_kode.bind("<Escape>", lambda e: self._tutup_saran())
        self.e_kode.bind("<FocusOut>", lambda e: self.after(200, self._cek_fokus_saran))
        self.lb_saran.bind("<ButtonRelease-1>", self._klik_saran)

        tf = ttk.Frame(f)
        tf.grid(row=1, column=0, sticky="nsew", padx=8)
        self.tree = ttk.Treeview(tf, columns=("nama", "harga", "qty", "sub"),
                                 show="headings", selectmode="browse")
        for c, t, w, a in (("nama", "Barang", 280, "w"), ("harga", "Harga", 90, "e"),
                           ("qty", "Qty", 50, "center"), ("sub", "Subtotal", 100, "e")):
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor=a)
        sb = ttk.Scrollbar(tf, command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        bt = ttk.Frame(f)
        bt.grid(row=2, column=0, sticky="ew", padx=8, pady=8)
        for t, cmd in (("Qty +", lambda: self.ubah_qty(1)), ("Qty -", lambda: self.ubah_qty(-1)),
                       ("Hapus item", self.hapus_item), ("Kosongkan", self.kosongkan)):
            ttk.Button(bt, text=t, command=cmd).pack(side="left", padx=2)

        self.v_marketing, self.v_rombongan, self.v_stiker = (
            tk.StringVar(), tk.StringVar(), tk.StringVar())
        self.lbl_info = ttk.Label(f, text="", foreground=AKSEN)
        self.lbl_info.grid(row=3, column=0, sticky="w", padx=8, pady=(0, 8))
        for v in (self.v_marketing, self.v_rombongan, self.v_stiker):
            v.trace_add("write", self._ringkas_info)
        self._ringkas_info()

        side = ttk.Frame(f, padding=10)
        side.grid(row=0, column=1, rowspan=4, sticky="nsew")
        ttk.Label(side, text="TOTAL").pack(anchor="w")
        self.lbl_total = ttk.Label(side, text="Rp 0", font=("Segoe UI", 28, "bold"))
        self.lbl_total.pack(anchor="w", pady=(0, 10))
        ttk.Label(side, text="Metode bayar").pack(anchor="w")
        self.metode = tk.StringVar(value="Tunai")
        cb = ttk.Combobox(side, textvariable=self.metode, values=METODE, state="readonly")
        cb.pack(fill="x", pady=(0, 8))
        cb.bind("<<ComboboxSelected>>", self.ganti_metode)
        ttk.Label(side, text="Uang diterima").pack(anchor="w")
        self.v_bayar = tk.StringVar()
        self.e_bayar = ttk.Entry(side, textvariable=self.v_bayar, font=("Segoe UI", 15))
        self.e_bayar.pack(fill="x")
        self.e_bayar.bind("<Return>", lambda e: self.bayar())
        pasang_ribuan(self.v_bayar, self.e_bayar)
        self.v_bayar.trace_add("write", self.hitung)
        qb = ttk.Frame(side)
        qb.pack(fill="x", pady=4)
        ttk.Button(qb, text="Uang pas", command=self.uang_pas).pack(side="left", padx=1)
        for n in (50000, 100000):
            ttk.Button(qb, text=f"{n // 1000}rb",
                       command=lambda n=n: self.v_bayar.set(str(n))).pack(side="left", padx=1)
        self.lbl_kembali = ttk.Label(side, text="Kembalian: Rp 0", font=("Segoe UI", 15, "bold"))
        self.lbl_kembali.pack(anchor="w", pady=8)
        ttk.Button(side, text="BAYAR  [F10]", command=self.bayar,
                   style="Aksen.TButton").pack(fill="x", ipady=10, pady=4)
        ttk.Button(side, text="Cetak ulang struk terakhir",
                   command=self.cetak_ulang).pack(fill="x", pady=2)
        ttk.Button(side, text="Daftar rombongan  [F3]",
                   command=self.input_rombongan).pack(fill="x", pady=2)
        self.lbl_last = ttk.Label(side, text="", foreground=HIJAU,
                                  font=("Segoe UI", 12, "bold"), wraplength=240)
        self.lbl_last.pack(anchor="w", pady=10)

    def _buat_jendela(self, judul, w, h):
        win = tk.Toplevel(self)
        win.title(judul)
        win.configure(bg=BG)
        win.geometry(f"{w}x{h}")
        win.withdraw()
        win.protocol("WM_DELETE_WINDOW", win.withdraw)
        win.bind("<Escape>", lambda e: win.withdraw())
        return win

    def buka_jendela(self, win):
        if win is self.t_lap:
            self.tampil_laporan()
            self.segarkan_pilihan_fee()
        win.deiconify()
        win.lift()
        win.focus_force()

    def _ringkas_info(self, *_):
        bagian = []
        if self.v_stiker.get().strip() or self.v_rombongan.get().strip():
            bagian.append(f"Stiker {self.v_stiker.get().strip()} - {self.v_rombongan.get().strip()}")
        if self.v_marketing.get().strip():
            bagian.append(f"Marketing: {self.v_marketing.get().strip()}")
        self.lbl_info.config(text="   |   ".join(bagian))

    def input_rombongan(self):
        """File > Input Rombongan: pilih No. stiker -> nama rombongan & marketing terisi otomatis."""
        if getattr(self, "_dlg_romb", None) is not None:
            self._dlg_romb.lift()
            return
        win = tk.Toplevel(self)
        self._dlg_romb = win
        win.title("Input Rombongan")
        win.transient(self)
        win.configure(bg=BG)
        win.resizable(False, False)

        # ---- daftar rombongan: cari / pilih, Enter atau klik 2x = langsung dipakai
        lf = ttk.Frame(win, padding=(18, 18, 18, 0))
        lf.pack(fill="x")
        ttk.Label(lf, text=f"Daftar rombongan HARI INI ({date.today().strftime('%d/%m/%Y')})"
                           " - ketik untuk mencari, Enter = pilih").pack(anchor="w")
        v_cari = tk.StringVar()
        e_cari = ttk.Entry(lf, textvariable=v_cari, width=50)
        e_cari.pack(fill="x", pady=(4, 4))
        lb_daf = tk.Listbox(lf, height=8, font=("Segoe UI", 11), bg=PANEL, fg=FG,
                            selectbackground=AKSEN, selectforeground="#000000",
                            highlightthickness=1, highlightbackground="#333333",
                            relief="flat", activestyle="none", exportselection=False)
        lb_daf.pack(fill="x")
        tampil = []

        def isi_daftar(*_):
            kata = v_cari.get().strip().lower()
            tampil[:] = [r for r in daftar_stiker()
                         if not kata or kata in f"{r['no']} {r['rombongan']}".lower()]
            lb_daf.delete(0, "end")
            for r in tampil:
                lb_daf.insert("end", f"{r['no']} - {r['rombongan']}")
            if tampil:
                lb_daf.selection_set(0)

        def pilih_daftar(*_):
            sel = lb_daf.curselection()
            if not sel:
                return "break"
            v_tmp.set(f"{tampil[sel[0]]['no']} - {tampil[sel[0]]['rombongan']}")
            terapkan()
            selesai()
            return "break"

        def ke_daftar(d):
            if tampil:
                lb_daf.focus_set()
                if d < 0:
                    lb_daf.selection_clear(0, "end")
                    lb_daf.selection_set(0)
            return "break"

        f = ttk.Frame(win, padding=18)
        f.pack()

        def label_stiker(no):
            r = ambil_stiker(no) if no else None
            return f"{no} - {r['rombongan']}" if r else no

        def daftar_label():
            return [f"{r['no']} - {r['rombongan']}" for r in daftar_stiker()]

        v_tmp = tk.StringVar(value=label_stiker(self.v_stiker.get().strip()))
        ttk.Label(f, text="No. stiker").grid(row=0, column=0, sticky="w", pady=6, padx=(0, 14))
        cb_stk = ttk.Combobox(f, textvariable=v_tmp, width=36, values=daftar_label())
        cb_stk.grid(row=0, column=1, sticky="w")
        ttk.Label(f, text="Rombongan").grid(row=1, column=0, sticky="w", pady=6, padx=(0, 14))
        e_romb = ttk.Entry(f, textvariable=self.v_rombongan, width=39)
        e_romb.grid(row=1, column=1, sticky="w")
        ttk.Label(f, text="Marketing").grid(row=2, column=0, sticky="w", pady=6, padx=(0, 14))
        cb_mk = ttk.Combobox(f, textvariable=self.v_marketing, width=36,
                             values=daftar_marketing())
        cb_mk.grid(row=2, column=1, sticky="w")
        ttk.Label(f, text="Stiker baru: ketik nomornya, isi nama rombongan, lalu OK (tersimpan).\n"
                          "Daftar ini per hari: besok mulai kosong, daftar hari lalu tetap tersimpan.\n"
                          "Berlaku untuk transaksi berikutnya, kosong lagi setelah dibayar.",
                  foreground=MUTED, font=("Segoe UI", 9), justify="left").grid(
            row=3, column=0, columnspan=2, sticky="w", pady=(4, 0))

        def no_dipilih():
            return v_tmp.get().split(" - ")[0].strip()

        def terapkan(*_):
            no = no_dipilih()
            self.v_stiker.set(no)
            r = ambil_stiker(no) if no else None
            if r:
                self.v_rombongan.set(r["rombongan"])
                if r["marketing"]:
                    self.v_marketing.set(r["marketing"])
                v_tmp.set(f"{no} - {r['rombongan']}")
            return r

        def tutup(*_):
            self._dlg_romb = None
            win.destroy()
            self.e_kode.focus_set()

        def selesai(*_):
            if no_dipilih() != self.v_stiker.get().strip():
                terapkan()
            no = self.v_stiker.get().strip()
            romb = self.v_rombongan.get().strip().upper()
            mk = self.v_marketing.get().strip().upper()
            if (no or romb) and not (no and romb):
                return messagebox.showwarning(
                    "Rombongan", "Nomor stiker dan nama rombongan harus terisi dua-duanya.",
                    parent=win)
            self.v_rombongan.set(romb)
            self.v_marketing.set(mk)
            if no:
                simpan_stiker(no, romb, mk)
            tutup()

        def kosongkan():
            for v in (self.v_marketing, self.v_rombongan, self.v_stiker, v_tmp):
                v.set("")
            cb_stk.focus_set()

        def hapus():
            no = no_dipilih()
            if not ambil_stiker(no):
                return messagebox.showinfo("Rombongan", "Pilih stiker yang sudah tersimpan.",
                                           parent=win)
            if messagebox.askyesno("Hapus stiker", f"Hapus stiker {no} dari daftar?\n"
                                   "(Riwayat transaksi tetap aman.)", parent=win):
                hapus_stiker(no)
                cb_stk.config(values=daftar_label())
                isi_daftar()
                kosongkan()

        bf = ttk.Frame(f)
        bf.grid(row=4, column=0, columnspan=2, sticky="w", pady=(14, 0))
        b_ok = ttk.Button(bf, text="OK", command=selesai, style="Aksen.TButton")
        b_ok.pack(side="left", padx=2)
        ttk.Button(bf, text="Kosongkan", command=kosongkan).pack(side="left", padx=2)
        ttk.Button(bf, text="Hapus stiker", command=hapus).pack(side="left", padx=2)

        def dari_stiker(*_):
            (b_ok if terapkan() else e_romb).focus_set()
            return "break"

        isi_daftar()
        v_cari.trace_add("write", isi_daftar)
        e_cari.bind("<Down>", lambda e: ke_daftar(1))
        e_cari.bind("<Return>", lambda e: pilih_daftar() if tampil else "break")
        lb_daf.bind("<Return>", pilih_daftar)
        lb_daf.bind("<Double-Button-1>", pilih_daftar)
        lb_daf.bind("<Up>", lambda e: (e_cari.focus_set(), "break")[1]
                    if lb_daf.curselection() == (0,) else None)
        cb_stk.bind("<Return>", dari_stiker)
        cb_stk.bind("<<ComboboxSelected>>", dari_stiker)
        e_romb.bind("<Return>", lambda e: cb_mk.focus_set())
        cb_mk.bind("<Return>", lambda e: b_ok.focus_set())
        b_ok.bind("<Return>", selesai)
        win.bind("<Escape>", tutup)
        win.protocol("WM_DELETE_WINDOW", tutup)
        win.update_idletasks()
        x = self.winfo_rootx() + (self.winfo_width() - win.winfo_width()) // 2
        y = self.winfo_rooty() + (self.winfo_height() - win.winfo_height()) // 3
        win.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        win.grab_set()
        win.focus_force()
        e_cari.focus_set()

    def retur_barang(self):
        """File > Retur Barang: cari struk, pilih barang & jumlah yang dikembalikan."""
        if getattr(self, "_dlg_retur", None) is not None:
            self._dlg_retur.lift()
            return
        win = tk.Toplevel(self)
        self._dlg_retur = win
        win.title("Retur Barang")
        win.transient(self)
        win.configure(bg=BG)
        win.geometry("760x560")
        st = dict(trx=None, items=[], rasio=1.0)
        v_no, v_alasan = tk.StringVar(), tk.StringVar()
        v_stok = tk.IntVar(value=1)

        top = ttk.Frame(win, padding=(12, 12, 12, 4))
        top.pack(fill="x")
        ttk.Label(top, text="No. struk (boleh nomor urutnya saja, mis. 12)").pack(anchor="w")
        fr = ttk.Frame(top)
        fr.pack(fill="x")
        e_no = ttk.Entry(fr, textvariable=v_no, width=24, font=("Segoe UI", 13))
        e_no.pack(side="left")
        lbl_trx = ttk.Label(win, text="", foreground=AKSEN, padding=(12, 4))
        lbl_trx.pack(anchor="w")

        tf = ttk.Frame(win, padding=(12, 0))
        tf.pack(fill="both", expand=True)
        tree = ttk.Treeview(tf, columns=("nama", "harga", "jual", "sudah", "retur"),
                            show="headings", selectmode="browse", height=9)
        for c, t, w, a in (("nama", "Barang", 300, "w"), ("harga", "Harga", 90, "e"),
                           ("jual", "Terjual", 70, "center"), ("sudah", "Sudah retur", 90, "center"),
                           ("retur", "RETUR", 70, "center")):
            tree.heading(c, text=t)
            tree.column(c, width=w, anchor=a)
        tree.pack(fill="both", expand=True)

        bt = ttk.Frame(win, padding=(12, 6))
        bt.pack(fill="x")
        lbl_refund = ttk.Label(win, text="Uang dikembalikan: Rp 0", font=("Segoe UI", 15, "bold"),
                               padding=(12, 0))

        def refresh():
            tree.delete(*tree.get_children())
            for i, it in enumerate(st["items"]):
                tree.insert("", "end", iid=str(i), values=(
                    it["nama"], num(it["harga"]), it["jual"], it["sudah"], it["qty"]))
            kotor = sum(it["harga"] * it["qty"] for it in st["items"])
            lbl_refund.config(text=f"Uang dikembalikan: {rp(int(kotor * st['rasio'] + 0.5))}")

        def cari(*_):
            no = no_struk_penuh(v_no.get())
            if not no:
                return
            d = ambil_untuk_retur(no)
            if not d:
                lbl_trx.config(text="")
                st.update(trx=None, items=[])
                refresh()
                return messagebox.showinfo("Retur", f"Struk {no} tidak ditemukan.", parent=win)
            t = d["trx"]
            sub = t["total"] + (t.get("diskon") or 0) - (t.get("ppn") or 0)
            st["rasio"] = t["total"] / sub if sub > 0 else 1.0
            st["trx"] = t
            st["items"] = [dict(it, qty=0) for it in d["items"]]
            v_no.set(t["no"])
            tambahan = "  (nilai retur disesuaikan diskon/PPN struk)" if abs(st["rasio"] - 1) > 1e-9 else ""
            lbl_trx.config(text=f"{t['no']}   {t['waktu'][8:10]}/{t['waktu'][5:7]}/{t['waktu'][:4]} "
                                f"{t['waktu'][11:16]}   {t['metode']}   Total {rp(t['total'])}{tambahan}")
            refresh()
            if tree.get_children():
                tree.selection_set("0")
                tree.focus_set()

        def ubah(d):
            s_ = tree.selection()
            if not s_:
                return
            it = st["items"][int(s_[0])]
            it["qty"] = max(0, min(it["jual"] - it["sudah"], it["qty"] + d))
            refresh()
            tree.selection_set(s_[0])

        def semua():
            for it in st["items"]:
                it["qty"] = it["jual"] - it["sudah"]
            refresh()

        def reset():
            for it in st["items"]:
                it["qty"] = 0
            refresh()

        def proses():
            pilih = [it for it in st["items"] if it["qty"] > 0]
            if not st["trx"] or not pilih:
                return messagebox.showwarning("Retur", "Pilih barang dan jumlah yang diretur "
                                                       "(tombol Retur +).", parent=win)
            kotor = sum(it["harga"] * it["qty"] for it in pilih)
            total = int(kotor * st["rasio"] + 0.5)
            if not messagebox.askyesno("Retur", f"Proses retur {rp(total)} "
                                                f"({st['trx']['metode']})?", parent=win):
                return
            try:
                d = simpan_retur(st["trx"], pilih, total, v_alasan.get().strip(),
                                 self.S["kasir"], bool(v_stok.get()))
            except ValueError as e:
                return messagebox.showwarning("Retur", str(e), parent=win)
            tunai = st["trx"]["metode"] == "Tunai"
            tutup()
            self.cetak_retur(d, tunai)
            messagebox.showinfo("Retur", f"Retur {d['no']} tersimpan.\n"
                                         f"Uang dikembalikan: {rp(total)} ({d['metode']})")

        def tutup(*_):
            self._dlg_retur = None
            win.destroy()
            self.e_kode.focus_set()

        ttk.Button(fr, text="Cari", command=cari).pack(side="left", padx=6)
        for t, cmd in (("Retur +", lambda: ubah(1)), ("Retur -", lambda: ubah(-1)),
                       ("Retur semua", semua), ("Reset", reset)):
            ttk.Button(bt, text=t, command=cmd).pack(side="left", padx=2)
        lbl_refund.pack(anchor="w")
        bw = ttk.Frame(win, padding=(12, 6, 12, 12))
        bw.pack(fill="x")
        ttk.Label(bw, text="Alasan").grid(row=0, column=0, sticky="w")
        ttk.Combobox(bw, textvariable=v_alasan, width=34, values=[
            "Barang rusak", "Salah barang", "Tidak jadi / kelebihan", "Kadaluarsa"]).grid(
            row=0, column=1, sticky="w", padx=8)
        tk.Checkbutton(bw, text="Kembalikan ke stok", variable=v_stok, bg=BG, fg=FG,
                       selectcolor=ENTRY, activebackground=BG, activeforeground=FG).grid(
            row=0, column=2, padx=8)
        ttk.Button(bw, text="PROSES RETUR", command=proses, style="Aksen.TButton").grid(
            row=1, column=0, columnspan=2, sticky="w", pady=(10, 0))
        ttk.Button(bw, text="Tutup", command=tutup).grid(row=1, column=2, pady=(10, 0))

        e_no.bind("<Return>", cari)
        tree.bind("<plus>", lambda e: ubah(1))
        tree.bind("<KP_Add>", lambda e: ubah(1))
        tree.bind("<minus>", lambda e: ubah(-1))
        tree.bind("<KP_Subtract>", lambda e: ubah(-1))
        tree.bind("<Return>", lambda e: ubah(1))
        tree.bind("<Double-Button-1>", lambda e: ubah(1))
        win.bind("<Escape>", tutup)
        win.protocol("WM_DELETE_WINDOW", tutup)
        win.update_idletasks()
        x = self.winfo_rootx() + (self.winfo_width() - win.winfo_width()) // 2
        y = self.winfo_rooty() + max((self.winfo_height() - win.winfo_height()) // 3, 0)
        win.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        win.grab_set()
        win.focus_force()
        e_no.focus_set()

    def cetak_retur(self, d, buka_laci):
        """Nota retur; untuk retur tunai laci ikut terbuka."""
        mode = self.S["struk"]
        try:
            if mode == "Tanpa cetak":
                if buka_laci and perintah_laci(self.S):
                    kirim_raw(INIT + perintah_laci(self.S), self.S["printer"])
            else:
                kirim_raw(buat_struk_retur(d, self.S, buka_laci), self.S["printer"])
        except Exception as e:
            messagebox.showerror("Printer bermasalah",
                                 f"Retur {d['no']} SUDAH tersimpan, tetapi nota gagal dicetak:\n{e}")

    def total(self):
        return sum(i["harga"] * i["qty"] for i in self.cart)

    def refresh(self, pilih=None):
        """Isi ulang keranjang; baris yang sedang dipilih tetap terpilih."""
        if pilih is None:
            pilih = self._sel()
        self.tree.delete(*self.tree.get_children())
        for i, it in enumerate(self.cart):
            self.tree.insert("", "end", iid=str(i), values=(
                it["nama"], num(it["harga"]), it["qty"], num(it["harga"] * it["qty"])))
        if pilih is not None and self.cart:
            pilih = max(0, min(pilih, len(self.cart) - 1))
            self.tree.selection_set(str(pilih))
            self.tree.focus(str(pilih))
        self.lbl_total.config(text=rp(self.total()))
        self.hitung()

    def hitung(self, *_):
        if self.metode.get() != "Tunai":
            self.lbl_kembali.config(text="Kembalian: Rp 0")
            return
        k = angka(self.v_bayar.get()) - self.total()
        if self.v_bayar.get() and k < 0:
            self.lbl_kembali.config(text=f"Kurang: {rp(-k)}")
        else:
            self.lbl_kembali.config(text=f"Kembalian: {rp(max(k, 0))}")

    def ganti_metode(self, *_):
        self.e_bayar.config(state="normal" if self.metode.get() == "Tunai" else "disabled")
        self.hitung()

    def uang_pas(self):
        self.metode.set("Tunai")
        self.ganti_metode()
        self.v_bayar.set(str(self.total()))

    # ---- dropdown saran barang
    def _pisah_qty(self, txt):
        qty = 1
        if "*" in txt:
            a, b = txt.split("*", 1)
            if a.strip().isdigit() and int(a) > 0:
                return int(a), b.strip()
        return qty, txt.strip()

    def _jadwal_saran(self, *_):
        if self._saran_job:
            self.after_cancel(self._saran_job)
        self._saran_job = self.after(120, self._tampil_saran)

    def _tampil_saran(self):
        self._saran_job = None
        _, q = self._pisah_qty(self.v_kode.get())
        minimal = MIN_SARAN_ANGKA if q.isdigit() else MIN_SARAN_HURUF
        if len(q) < minimal:
            return self._tutup_saran()
        self.saran = saran_produk(q)
        if not self.saran:
            return self._tutup_saran()
        self.lb_saran.delete(0, "end")
        for r in self.saran:
            self.lb_saran.insert("end", f"{r['nama']}   -   {rp(r['harga'])}   [{r['kode']}]")
        self.lb_saran.config(height=min(len(self.saran), 8))
        self.lb_saran.place(in_=self.e_kode, x=0, rely=1.0, relwidth=1.0)
        self.lb_saran.lift()

    def _tutup_saran(self):
        self.lb_saran.place_forget()
        self.saran = []
        return "break"

    def _saran_terbuka(self):
        return bool(self.saran) and self.lb_saran.winfo_ismapped()

    def _gerak_saran(self, d):
        if not self._saran_terbuka():
            return
        cur = self.lb_saran.curselection()
        i = (cur[0] + d) if cur else (0 if d > 0 else -1)
        self.lb_saran.selection_clear(0, "end")
        if 0 <= i < len(self.saran):
            self.lb_saran.selection_set(i)
            self.lb_saran.see(i)
        return "break"

    def _klik_saran(self, e):
        i = self.lb_saran.nearest(e.y)
        if 0 <= i < len(self.saran):
            self._pilih_saran(self.saran[i])

    def _pilih_saran(self, r):
        qty, _ = self._pisah_qty(self.v_kode.get())
        self._tutup_saran()
        self.masukkan(r, qty)
        self.e_kode.delete(0, "end")
        self.e_kode.focus_set()

    def _cek_fokus_saran(self):
        if self.focus_get() not in (self.e_kode, self.lb_saran):
            self._tutup_saran()

    def tambah(self, *_):
        if self._saran_terbuka():  # Enter saat ada baris yang disorot = pilih baris itu
            sel = self.lb_saran.curselection()
            if sel:
                return self._pilih_saran(self.saran[sel[0]])
        self._tutup_saran()
        txt = self.e_kode.get().strip()
        if not txt:
            return
        qty = 1
        if "*" in txt:
            a, b = txt.split("*", 1)
            if a.strip().isdigit() and int(a) > 0:
                qty, txt = int(a), b.strip()
        hasil = cari_produk(txt) or saran_produk(txt, 30)
        if not hasil:
            messagebox.showinfo("Kasir", f"Barang '{txt}' tidak ditemukan.\n"
                                         "Tambahkan dulu di tab Produk.")
            self.e_kode.select_range(0, "end")
            return
        r = hasil[0] if len(hasil) == 1 else self.pilih_produk(hasil)
        if r:
            self.masukkan(r, qty)
            self.e_kode.delete(0, "end")
        self.e_kode.focus_set()

    def pilih_produk(self, rows):
        win = tk.Toplevel(self)
        win.title("Pilih barang")
        win.transient(self)
        win.grab_set()
        win.configure(bg=BG)
        lb = tk.Listbox(win, width=55, height=min(len(rows), 12), font=("Segoe UI", 11),
                        bg=PANEL, fg=FG, selectbackground=AKSEN, selectforeground="#000000",
                        highlightthickness=0, relief="flat")
        for r in rows:
            lb.insert("end", f"{r['nama']}   -   {rp(r['harga'])}")
        lb.pack(padx=10, pady=10)
        lb.selection_set(0)
        lb.focus_set()
        hasil = []

        def ok(*_):
            s = lb.curselection()
            if s:
                hasil.append(rows[s[0]])
            win.destroy()

        lb.bind("<Return>", ok)
        lb.bind("<Double-Button-1>", ok)
        win.bind("<Escape>", lambda e: win.destroy())
        self.wait_window(win)
        return hasil[0] if hasil else None

    def masukkan(self, r, qty):
        ada = next((i for i in self.cart if i["kode"] == r["kode"]), None)
        sudah = ada["qty"] if ada else 0
        if r["stok"] is not None and sudah + qty > r["stok"]:
            messagebox.showwarning("Stok", f"Stok '{r['nama']}' tinggal {r['stok']}.")
            return
        if ada:
            ada["qty"] += qty
        else:
            fm = r.get("fee_marketing")
            if fm is None:  # barang tanpa fee marketing sendiri -> pakai standar Pengaturan
                fm = _persen(self.S.get("fee_marketing")) or 0.0
            self.cart.append(dict(kode=r["kode"], nama=r["nama"], harga=r["harga"], qty=qty,
                                  fee_biro=r.get("fee_biro") or 0.0, fee_marketing=fm))
        self.refresh()

    def _sel(self):
        s = self.tree.selection()
        return int(s[0]) if s else None

    def ubah_qty(self, d):
        i = self._sel()
        if i is None:
            return
        it = self.cart[i]
        baru = it["qty"] + d
        if baru <= 0:
            del self.cart[i]  # baris berikutnya (yang naik ke posisi ini) ikut terpilih
        else:
            stok = get_stok(it["kode"])
            if d > 0 and stok is not None and baru > stok:
                return messagebox.showwarning("Stok", f"Stok '{it['nama']}' tinggal {stok}.")
            it["qty"] = baru
        self.refresh()

    def hapus_item(self):
        i = self._sel()
        if i is not None:
            del self.cart[i]
            self.refresh()

    def kosongkan(self):
        if self.cart and messagebox.askyesno("Kasir", "Kosongkan semua belanjaan?"):
            self.cart = []
            self.v_bayar.set("")
            self.refresh()

    def bayar(self):
        """F10 / tombol BAYAR: buka jendela Pembayaran."""
        if not self.cart:
            return messagebox.showwarning("Kasir", "Belum ada barang.")
        if getattr(self, "_dlg_bayar", None) is not None:
            return
        sub, metode = self.total(), self.metode.get()
        tunai = metode == "Tunai"

        win = tk.Toplevel(self)
        self._dlg_bayar = win
        win.title("Pembayaran")
        win.transient(self)
        win.configure(bg=BG)
        win.resizable(False, False)
        f = tk.Frame(win, bg=BG, padx=26, pady=18)
        f.pack()
        FL, FB = ("Segoe UI", 12), ("Segoe UI", 14, "bold")

        v_persen, v_diskon = tk.StringVar(value="0"), tk.StringVar(value="0")
        v_bayar, v_ppn = tk.StringVar(), tk.IntVar(value=0)
        st = dict(src="persen", edit=False, total=sub, diskon=0, ppn=0)
        sibuk = [False]

        def label(r, teks_, **kw):
            tk.Label(f, text=teks_, bg=BG, fg=kw.pop("fg", FG), font=kw.pop("font", FL),
                     anchor="w", **kw).grid(row=r, column=0, sticky="w", pady=5)

        def nilai(r, teks_, col=2, **kw):
            l = tk.Label(f, text=teks_, bg=BG, fg=kw.pop("fg", FG),
                         font=kw.pop("font", FL), anchor="e", **kw)
            l.grid(row=r, column=col, sticky="e", pady=5, padx=(10, 0))
            return l

        def kotak(var, width=14, font=FL, parent=f):
            return tk.Entry(parent, textvariable=var, width=width, font=font, justify="right",
                            bg=ENTRY, fg=FG, insertbackground=FG, relief="flat",
                            highlightthickness=1, highlightbackground=MUTED,
                            highlightcolor=AKSEN)

        label(0, "SUB TOTAL")
        nilai(0, rp(sub), font=FB)

        label(1, "DISKON")
        fd = tk.Frame(f, bg=BG)
        fd.grid(row=1, column=1, sticky="e", padx=(10, 0))
        e_persen = kotak(v_persen, 6, parent=fd)
        e_persen.pack(side="left")
        tk.Label(fd, text="%", bg=BG, fg=FG, font=FL).pack(side="left")
        e_diskon = kotak(v_diskon, 12)
        e_diskon.grid(row=1, column=2, sticky="e", padx=(10, 0))
        pasang_ribuan(v_diskon, e_diskon)

        cb = tk.Checkbutton(f, text=f"PPN {PPN_PERSEN}%", variable=v_ppn, bg=BG, fg=FG,
                            selectcolor=ENTRY, activebackground=BG, activeforeground=FG,
                            font=FL, anchor="w")
        cb.grid(row=2, column=0, columnspan=2, sticky="w", pady=5)
        l_ppn = nilai(2, "Rp 0")

        label(3, "TOTAL", font=FB)
        l_total = nilai(3, rp(sub), font=("Segoe UI", 22, "bold"), fg=AKSEN)

        label(4, "BAYAR")
        e_bayar = kotak(v_bayar, 16, ("Segoe UI", 16, "bold"))
        e_bayar.grid(row=4, column=1, columnspan=2, sticky="e", pady=5, padx=(10, 0))
        pasang_ribuan(v_bayar, e_bayar)

        label(5, "KEMBALI", font=FB)
        l_kembali = nilai(5, "Rp 0", font=("Segoe UI", 16, "bold"), fg=HIJAU)

        if not tunai:
            tk.Label(f, text=f"Metode: {metode} (dibayar sesuai total)", bg=BG, fg=MUTED,
                     font=("Segoe UI", 10)).grid(row=6, column=0, columnspan=3, sticky="w")

        def hitung_kembali(*_):
            bayar = angka(v_bayar.get()) if tunai else st["total"]
            k = bayar - st["total"]
            if k < 0:
                l_kembali.config(text=f"Kurang {rp(-k)}", fg="#f87171")
            else:
                l_kembali.config(text=rp(k), fg=HIJAU)

        def hitung_total(*_):
            if sibuk[0]:
                return
            sibuk[0] = True
            try:
                if st["src"] == "persen":
                    try:
                        pr = float(v_persen.get().replace(",", ".") or 0)
                    except ValueError:
                        pr = 0.0
                    pr = min(max(pr, 0.0), 100.0)
                    dis = int(round(sub * pr / 100))
                    v_diskon.set(num(dis))
                else:
                    dis = min(angka(v_diskon.get()), sub)
                    pr = dis * 100.0 / sub if sub else 0.0
                    v_persen.set(f"{pr:.2f}".replace(".", ",").rstrip("0").rstrip(","))
                ppn = int(round((sub - dis) * PPN_PERSEN / 100)) if v_ppn.get() else 0
                st.update(diskon=dis, ppn=ppn, total=sub - dis + ppn)
                l_ppn.config(text=rp(ppn))
                l_total.config(text=rp(st["total"]))
                if tunai and not st["edit"]:
                    v_bayar.set(num(st["total"]))
            finally:
                sibuk[0] = False
            hitung_kembali()

        def ubah_persen(*_):
            if not sibuk[0]:
                st["src"] = "persen"
                hitung_total()

        def ubah_nominal(*_):
            if not sibuk[0]:
                st["src"] = "nominal"
                hitung_total()

        def ubah_bayar(*_):
            if not sibuk[0]:
                st["edit"] = True
            hitung_kembali()

        v_persen.trace_add("write", ubah_persen)
        v_diskon.trace_add("write", ubah_nominal)
        v_ppn.trace_add("write", hitung_total)
        v_bayar.trace_add("write", ubah_bayar)

        # isi awal: uang yang sudah diketik di layar utama, kalau tidak ada = total
        if tunai and angka(self.v_bayar.get()):
            st["edit"] = True
            v_bayar.set(num(angka(self.v_bayar.get())))
        hitung_total()
        if not tunai:
            e_bayar.config(state="disabled")
            v_bayar.set(num(st["total"]))

        def tutup(*_):
            self._dlg_bayar = None
            win.destroy()

        def simpan(*_):
            bayar = angka(v_bayar.get()) if tunai else st["total"]
            if bayar < st["total"]:
                messagebox.showwarning("Kasir", "Uang diterima kurang.", parent=win)
                e_bayar.focus_set()
                return
            dis, ppn, total = st["diskon"], st["ppn"], st["total"]
            tutup()
            self.selesai_bayar(total, bayar, metode, dis, ppn)

        bf = tk.Frame(f, bg=BG)
        bf.grid(row=7, column=0, columnspan=3, pady=(16, 0))
        tk.Button(bf, text="Simpan  [Enter]", command=simpan, bg=AKSEN, fg="#000000",
                  activebackground="#ff9a52", font=("Segoe UI", 12, "bold"), relief="flat",
                  padx=18, pady=6).pack(side="left", padx=6)
        tk.Button(bf, text="Batal  [Esc]", command=tutup, bg=PANEL, fg=FG,
                  activebackground=ENTRY, activeforeground=FG, font=("Segoe UI", 12),
                  relief="flat", padx=18, pady=6).pack(side="left", padx=6)

        for e in (e_persen, e_diskon):  # Enter di kolom diskon = lanjut ke BAYAR
            e.bind("<Return>", lambda ev: (e_bayar.focus_set(), "break")[1])
        e_bayar.bind("<Return>", simpan)
        e_bayar.bind("<KP_Enter>", simpan)
        win.bind("<Escape>", tutup)
        win.bind("<F10>", lambda e: "break")
        win.protocol("WM_DELETE_WINDOW", tutup)

        win.update_idletasks()  # taruh di tengah jendela utama
        x = self.winfo_rootx() + (self.winfo_width() - win.winfo_width()) // 2
        y = self.winfo_rooty() + (self.winfo_height() - win.winfo_height()) // 2
        win.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        win.grab_set()
        win.focus_force()
        if tunai:
            e_bayar.focus_set()
            e_bayar.select_range(0, "end")
        else:
            e_persen.focus_set()

    def selesai_bayar(self, total, bayar, metode, diskon=0, ppn=0):
        try:
            d = simpan_transaksi(self.cart, total, bayar, bayar - total, metode, self.S["kasir"],
                                 self.v_marketing.get().strip().upper(),
                                 self.v_rombongan.get().strip().upper(),
                                 self.v_stiker.get().strip(), diskon, ppn)
        except ValueError as e:
            return messagebox.showwarning("Stok", str(e))
        self.last = d
        self.cart = []
        self.v_bayar.set("")
        for v in (self.v_marketing, self.v_rombongan, self.v_stiker):
            v.set("")
        self.metode.set("Tunai")
        self.ganti_metode()
        self.refresh()
        self.lbl_last.config(text=f"{d['no']}\nKembalian: {rp(d['kembali'])}"
                             if metode == "Tunai" else f"{d['no']} ({metode}) selesai")
        self.proses_struk(d, metode == "Tunai")
        if metode == "Tunai":
            self.popup_kembalian(d)
        self.e_kode.focus_set()

    def popup_kembalian(self, d):
        """Jendela besar berisi uang kembalian; tutup dengan Enter."""
        win = tk.Toplevel(self)
        win.title("Kembalian")
        win.transient(self)
        win.configure(bg=BG)
        win.resizable(False, False)
        f = tk.Frame(win, bg=BG, padx=50, pady=30)
        f.pack()
        tk.Label(f, text="KEMBALIAN", bg=BG, fg=MUTED, font=("Segoe UI", 18, "bold")).pack()
        tk.Label(f, text=rp(d["kembali"]), bg=BG, fg=HIJAU if d["kembali"] else FG,
                 font=("Segoe UI", 60, "bold")).pack(pady=(4, 14))
        tk.Label(f, text=f"Total {rp(d['total'])}     Diterima {rp(d['bayar'])}",
                 bg=BG, fg=FG, font=("Segoe UI", 14)).pack()
        tk.Label(f, text=d["no"], bg=BG, fg=MUTED, font=("Segoe UI", 11)).pack(pady=(4, 16))
        tk.Button(f, text="OK  [Enter]", command=win.destroy, bg=AKSEN, fg="#000000",
                  activebackground="#ff9a52", font=("Segoe UI", 16, "bold"), relief="flat",
                  padx=30, pady=8).pack()
        for key in ("<Return>", "<KP_Enter>", "<Escape>", "<space>"):
            win.bind(key, lambda e: win.destroy())
        win.update_idletasks()  # taruh di tengah jendela utama
        x = self.winfo_rootx() + (self.winfo_width() - win.winfo_width()) // 2
        y = self.winfo_rooty() + (self.winfo_height() - win.winfo_height()) // 2
        win.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        win.grab_set()
        win.focus_force()
        self.wait_window(win)

    def proses_struk(self, d, buka_laci):
        mode = self.S["struk"]
        if mode == "Tanya dulu" and not messagebox.askyesno("Struk", "Cetak struk?"):
            mode = "Tanpa cetak"
        if mode == "Tanpa cetak":  # laci tetap terbuka untuk tunai
            if buka_laci and perintah_laci(self.S):
                try:
                    kirim_raw(INIT + perintah_laci(self.S), self.S["printer"])
                except Exception as e:
                    messagebox.showerror("Printer bermasalah", str(e))
            return
        self.cetak(d, buka_laci)

    def cetak(self, d, buka_laci):
        try:
            kirim_raw(buat_struk(d, self.S, buka_laci), self.S["printer"])
        except Exception as e:
            messagebox.showerror(
                "Printer bermasalah",
                f"Transaksi {d['no']} SUDAH tersimpan, tetapi struk gagal dicetak:\n{e}\n\n"
                "Gunakan File > Buka Laci (atau F12) dan 'Cetak ulang struk terakhir'.")

    def cetak_ulang(self):
        if not self.last:
            return messagebox.showinfo("Kasir", "Belum ada transaksi.")
        self.cetak(self.last, buka_laci=False)

    def laci_otomatis(self):
        """F12: buka laci langsung tanpa tanya alasan (tetap dicatat di log laci)."""
        if not perintah_laci(self.S):
            return messagebox.showinfo("Laci", "Laci dinonaktifkan di Pengaturan.")
        try:
            kirim_raw(INIT + perintah_laci(self.S), self.S["printer"])
            catat_laci(self.S["kasir"], "Buka laci (F12)")
        except Exception as e:
            messagebox.showerror("Printer bermasalah", str(e))

    def laci_manual(self):
        if not perintah_laci(self.S):
            return messagebox.showinfo("Laci", "Laci dinonaktifkan di Pengaturan.")
        alasan = simpledialog.askstring("Buka laci", "Alasan membuka laci\n(mis. tukar uang):",
                                        parent=self)
        if not alasan:
            return
        try:
            kirim_raw(INIT + perintah_laci(self.S), self.S["printer"])
            catat_laci(self.S["kasir"], alasan.strip())
        except Exception as e:
            messagebox.showerror("Printer bermasalah", str(e))

    # ------------------------------------------------------------ PRODUK
    def build_produk(self):
        f = self.t_produk
        top = ttk.Frame(f)
        top.pack(fill="x", padx=8, pady=8)
        ttk.Label(top, text="Cari (kode / nama / kategori):").pack(side="left")
        self.v_cari = tk.StringVar()
        self.v_cari.trace_add("write", lambda *_: self.muat_produk())
        ttk.Entry(top, textvariable=self.v_cari, width=30).pack(side="left", padx=6)
        ttk.Button(top, text="Impor Data Barang (CSV)", command=self.impor_csv).pack(side="right")

        tf = ttk.Frame(f)
        tf.pack(fill="both", expand=True, padx=8)
        self.ptree = ttk.Treeview(tf, columns=("kode", "nama", "kategori", "harga", "stok"),
                                  show="headings", selectmode="browse")
        for c, t, w, a in (("kode", "Kode / Barcode", 130, "w"), ("nama", "Nama", 300, "w"),
                           ("kategori", "Kategori", 120, "w"),
                           ("harga", "Harga", 90, "e"), ("stok", "Stok", 60, "center")):
            self.ptree.heading(c, text=t)
            self.ptree.column(c, width=w, anchor=a)
        sb = ttk.Scrollbar(tf, command=self.ptree.yview)
        self.ptree.configure(yscrollcommand=sb.set)
        self.ptree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.ptree.bind("<<TreeviewSelect>>", self.isi_form)

        fr = ttk.LabelFrame(f, text="Tambah / ubah produk (kode sama = ubah)", padding=8)
        fr.pack(fill="x", padx=8, pady=8)
        self.pv = {k: tk.StringVar() for k in ("kode", "nama", "harga", "stok")}
        for col, (k, lbl, w) in enumerate((("kode", "Kode / Barcode", 16), ("nama", "Nama", 28),
                                           ("harga", "Harga", 10),
                                           ("stok", "Stok (kosong = tak dilacak)", 10))):
            ttk.Label(fr, text=lbl).grid(row=0, column=col, sticky="w", padx=4)
            e = ttk.Entry(fr, textvariable=self.pv[k], width=w)
            e.grid(row=1, column=col, padx=4)
            if k == "harga":
                pasang_ribuan(self.pv[k], e)
        bf = ttk.Frame(fr)
        bf.grid(row=2, column=0, columnspan=4, sticky="w", pady=(8, 0))
        ttk.Button(bf, text="Simpan", command=self.simpan_produk).pack(side="left", padx=2)
        ttk.Button(bf, text="Baru", command=self.form_baru).pack(side="left", padx=2)
        ttk.Button(bf, text="Hapus", command=self.hapus_produk).pack(side="left", padx=2)
        self.muat_produk()

    def muat_produk(self):
        q = f"%{self.v_cari.get().strip()}%"
        self.ptree.delete(*self.ptree.get_children())
        with conn() as c:
            rows = c.execute("SELECT * FROM produk WHERE kode LIKE ? OR nama LIKE ? "
                             "OR kategori LIKE ? ORDER BY nama LIMIT 500", (q, q, q)).fetchall()
        for r in rows:
            self.ptree.insert("", "end", iid=r["kode"], values=(
                r["kode"], r["nama"], r["kategori"] or "", num(r["harga"]),
                "" if r["stok"] is None else r["stok"]))

    def isi_form(self, *_):
        s = self.ptree.selection()
        if not s:
            return
        with conn() as c:
            r = c.execute("SELECT * FROM produk WHERE kode=?", (s[0],)).fetchone()
        if r:
            self.pv["kode"].set(r["kode"])
            self.pv["nama"].set(r["nama"])
            self.pv["harga"].set(num(r["harga"]))
            self.pv["stok"].set("" if r["stok"] is None else str(r["stok"]))

    def form_baru(self):
        for v in self.pv.values():
            v.set("")

    def simpan_produk(self):
        kode, nama = self.pv["kode"].get().strip(), self.pv["nama"].get().strip()
        if not kode or not nama:
            return messagebox.showwarning("Produk", "Kode dan nama wajib diisi.")
        harga = angka(self.pv["harga"].get())
        stok_txt = self.pv["stok"].get().strip()
        stok = angka(stok_txt) if stok_txt else None
        with conn() as c:
            c.execute("INSERT INTO produk(kode,nama,harga,stok) VALUES(?,?,?,?) "
                      "ON CONFLICT(kode) DO UPDATE SET nama=excluded.nama, "
                      "harga=excluded.harga, stok=excluded.stok", (kode, nama, harga, stok))
        self.form_baru()
        self.muat_produk()

    def hapus_produk(self):
        kode = self.pv["kode"].get().strip()
        if kode and messagebox.askyesno("Produk", f"Hapus produk '{kode}'?\n"
                                                  "(Riwayat transaksi tetap aman.)"):
            with conn() as c:
                c.execute("DELETE FROM produk WHERE kode=?", (kode,))
                c.execute("DELETE FROM barcode_alias WHERE kode=?", (kode,))
            self.form_baru()
            self.muat_produk()

    def impor_csv(self):
        path = filedialog.askopenfilename(
            title="Pilih file CSV Data Barang",
            filetypes=[("CSV", "*.csv"), ("Semua file", "*.*")])
        if not path:
            return
        try:
            data = baca_csv_produk(path)
        except Exception as e:
            return messagebox.showerror("Impor gagal", str(e))
        catatan = data["dilewati"] + data["bentrok"]
        if not data["rows"]:
            return messagebox.showwarning("Impor", "Tidak ada produk valid di file ini.\n\n"
                                          + "\n".join(catatan[:10]))
        with conn() as c:
            ada = {r[0] for r in c.execute("SELECT kode FROM produk")}
        n_ada = sum(1 for r in data["rows"] if r["kode"] in ada)
        n_alias = sum(len(r["alias"]) for r in data["rows"])

        win = tk.Toplevel(self)
        win.title("Impor Data Barang")
        win.transient(self)
        win.grab_set()
        win.configure(bg=BG)
        f = ttk.Frame(win, padding=12)
        f.pack(fill="both", expand=True)
        ttk.Label(f, justify="left", text=(
            f"File: {os.path.basename(path)}\n"
            f"Produk valid: {num(len(data['rows']))}  "
            f"(baru {num(len(data['rows']) - n_ada)}, sudah ada {num(n_ada)})\n"
            f"Barcode tambahan (1 barang, banyak barcode): {num(n_alias)}\n"
            f"Duplikat identik digabung: {data['sama']}   "
            f"Dilewati: {len(data['dilewati'])}   Data bentrok: {len(data['bentrok'])}")
                  ).pack(anchor="w")
        v_stok = tk.BooleanVar(value=data["stok_ada"])
        v_ubah = tk.BooleanVar(value=True)
        ttk.Checkbutton(f, text="Pakai kolom Stok dari file (stok dilacak)",
                        variable=v_stok).pack(anchor="w", pady=(10, 0))
        if not data["stok_ada"]:
            ttk.Label(f, foreground="#fbbf24", wraplength=520, text=(
                "Semua stok di file ini = 0. Jika dicentang, semua barang akan ditolak "
                "kasir ('stok tinggal 0'). Biarkan kosong agar stok tidak dilacak.")
                      ).pack(anchor="w")
        ttk.Checkbutton(f, text="Perbarui produk yang kodenya sudah ada (nama, harga, kategori, dll.)",
                        variable=v_ubah).pack(anchor="w", pady=(6, 0))
        if catatan:
            ttk.Label(f, text="Catatan (baris yang dilewati / bentrok):").pack(anchor="w", pady=(10, 2))
            tf = ttk.Frame(f)
            tf.pack(fill="both", expand=True)
            t = tk.Text(tf, width=80, height=9, wrap="word", bg=PANEL, fg=FG,
                        insertbackground=FG, relief="flat")
            sb = ttk.Scrollbar(tf, command=t.yview)
            t.configure(yscrollcommand=sb.set)
            t.insert("1.0", "\n".join(catatan))
            t.config(state="disabled")
            t.pack(side="left", fill="both", expand=True)
            sb.pack(side="right", fill="y")

        def jalankan():
            try:
                baru, ubah, lewat = impor_produk(data, v_stok.get(), v_ubah.get())
            except Exception as e:
                return messagebox.showerror("Impor gagal", str(e), parent=win)
            win.destroy()
            self.muat_produk()
            messagebox.showinfo("Impor selesai",
                                f"Baru: {num(baru)}\nDiperbarui: {num(ubah)}\n"
                                f"Dilewati (sudah ada): {num(lewat)}")

        bf = ttk.Frame(f)
        bf.pack(anchor="e", pady=(12, 0))
        ttk.Button(bf, text="Impor sekarang", command=jalankan).pack(side="left", padx=2)
        ttk.Button(bf, text="Batal", command=win.destroy).pack(side="left", padx=2)

    # ------------------------------------------------------------ LAPORAN
    def build_laporan(self):
        f = self.t_lap
        top = ttk.Frame(f)
        top.pack(fill="x", padx=8, pady=8)
        ttk.Label(top, text="Tanggal (TTTT-BB-HH):").pack(side="left")
        self.v_tgl = tk.StringVar(value=date.today().isoformat())
        ttk.Entry(top, textvariable=self.v_tgl, width=12).pack(side="left", padx=6)
        for t, cmd in (("Tampilkan", self.tampil_laporan), ("Cetak laporan", self.cetak_laporan),
                       ("Ekspor CSV", self.ekspor_laporan)):
            ttk.Button(top, text=t, command=cmd).pack(side="left", padx=2)
        fee = ttk.LabelFrame(f, text="Laporan Bonus Biro & Fee Marketing (PDF)", padding=8)
        fee.pack(side="bottom", fill="x", padx=8, pady=(0, 8))
        hari = date.today()
        self.v_fdari = tk.StringVar(value=hari.replace(day=1).isoformat())
        self.v_fsampai = tk.StringVar(value=hari.isoformat())
        self.v_fstiker, self.v_fmark = tk.StringVar(value="Semua"), tk.StringVar(value="Semua")
        ttk.Label(fee, text="Dari (TTTT-BB-HH)").grid(row=0, column=0, sticky="w", padx=4)
        ttk.Label(fee, text="Sampai").grid(row=0, column=1, sticky="w", padx=4)
        ttk.Label(fee, text="Rombongan / stiker (untuk PDF Biro)").grid(
            row=0, column=2, sticky="w", padx=4)
        ttk.Label(fee, text="Marketing (untuk PDF Marketing)").grid(
            row=0, column=3, sticky="w", padx=4)
        ttk.Entry(fee, textvariable=self.v_fdari, width=14).grid(row=1, column=0, padx=4)
        ttk.Entry(fee, textvariable=self.v_fsampai, width=14).grid(row=1, column=1, padx=4)
        self.cb_fstiker = ttk.Combobox(fee, textvariable=self.v_fstiker, width=30,
                                       state="readonly")
        self.cb_fstiker.grid(row=1, column=2, padx=4)
        self.cb_fmark = ttk.Combobox(fee, textvariable=self.v_fmark, width=22, state="readonly")
        self.cb_fmark.grid(row=1, column=3, padx=4)
        bp = ttk.Frame(fee)
        bp.grid(row=2, column=0, columnspan=4, sticky="w", pady=(8, 0))
        ttk.Button(bp, text="PDF Bonus Biro", command=self.buat_pdf_biro,
                   style="Aksen.TButton").pack(side="left", padx=2)
        ttk.Button(bp, text="PDF Fee Marketing", command=self.buat_pdf_marketing,
                   style="Aksen.TButton").pack(side="left", padx=2)
        ttk.Button(bp, text="Gabung dari banyak kasir (PDF Biro)",
                   command=self.buat_pdf_biro_gabungan).pack(side="left", padx=(14, 2))
        ttk.Label(bp, text="  PDF terbuka otomatis, tinggal Ctrl+P untuk cetak.",
                  foreground=MUTED, font=("Segoe UI", 9)).pack(side="left")
        self.segarkan_pilihan_fee()
        pan = ttk.Frame(f)
        pan.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self.txt = tk.Text(pan, width=44, font=("Consolas", 10), state="disabled",
                           bg=PANEL, fg=FG, insertbackground=FG, relief="flat")
        self.txt.pack(side="left", fill="y")
        rt = ttk.Frame(pan)
        rt.pack(side="left", fill="both", expand=True, padx=(8, 0))
        self.ltree = ttk.Treeview(rt, columns=("no", "jam", "metode", "total"),
                                  show="headings", selectmode="browse")
        for c, t, w, a in (("no", "No", 110, "w"), ("jam", "Jam", 60, "center"),
                           ("metode", "Metode", 80, "w"), ("total", "Total", 100, "e")):
            self.ltree.heading(c, text=t)
            self.ltree.column(c, width=w, anchor=a)
        self.ltree.pack(fill="both", expand=True)
        ttk.Button(rt, text="Cetak ulang struk terpilih",
                   command=self.cetak_pilihan).pack(anchor="e", pady=6)
        self.tampil_laporan()

    def segarkan_pilihan_fee(self):
        self.cb_fstiker.config(values=["Semua"] + [f"{r['no']} - {r['rombongan']}"
                                                   for r in daftar_stiker_semua()])
        self.cb_fmark.config(values=["Semua"] + daftar_marketing())

    def _siap_pdf(self, prefix):
        dari, sampai = self.v_fdari.get().strip(), self.v_fsampai.get().strip()
        try:
            datetime.strptime(dari, "%Y-%m-%d")
            datetime.strptime(sampai, "%Y-%m-%d")
        except ValueError:
            messagebox.showwarning("Laporan", "Format tanggal harus TTTT-BB-HH,\n"
                                              "contoh 2026-12-09.", parent=self.t_lap)
            return None
        if dari > sampai:
            messagebox.showwarning("Laporan", "Tanggal 'Dari' tidak boleh setelah 'Sampai'.",
                                   parent=self.t_lap)
            return None
        folder = os.path.join(BASE, "laporan_pdf")
        os.makedirs(folder, exist_ok=True)
        nama = f"{prefix}_{dari}_sd_{sampai}_{datetime.now().strftime('%H%M%S')}.pdf"
        return dari, sampai, os.path.join(folder, nama)

    def _buka_pdf(self, path):
        try:
            os.startfile(path)  # buka di aplikasi PDF bawaan Windows
        except Exception:
            messagebox.showinfo("Laporan", f"PDF tersimpan di:\n{path}", parent=self.t_lap)

    def buat_pdf_biro(self):
        sp = self._siap_pdf("Bonus-Biro")
        if not sp:
            return
        dari, sampai, path = sp
        pilih = self.v_fstiker.get()
        stiker = "" if pilih == "Semua" else pilih.split(" - ")[0].strip()
        if not pdf_biro(dari, sampai, stiker, self.S, path):
            return messagebox.showinfo("Laporan", "Tidak ada belanja rombongan (bernomor stiker) "
                                                  "pada periode ini.", parent=self.t_lap)
        self._buka_pdf(path)

    def buat_pdf_biro_gabungan(self):
        """Pilih kasir.db dari tiap komputer kasir -> digabung -> PDF Bonus Biro per rombongan."""
        files = filedialog.askopenfilenames(
            parent=self.t_lap, title="Pilih kasir.db dari tiap komputer kasir (boleh banyak)",
            filetypes=[("Database kasir", "*.db"), ("Semua file", "*.*")])
        if not files:
            return
        sp = self._siap_pdf("Bonus-Biro-Gabungan")
        if not sp:
            return
        dari, sampai, path = sp
        pilih = self.v_fstiker.get()
        stiker = "" if pilih == "Semua" else pilih.split(" - ")[0].strip()
        gab = os.path.join(tempfile.gettempdir(), "kasir_gabungan.db")
        try:
            ringkas = gabung_db(list(files), gab)
            with pakai_db(gab):
                ok = pdf_biro(dari, sampai, stiker, self.S, path)
        except Exception as e:
            return messagebox.showerror("Gabung gagal", str(e), parent=self.t_lap)
        finally:
            try:
                os.remove(gab)
            except OSError:
                pass
        info = "\n".join(f"- {n}: {j} transaksi" + (f" ({cat})" if cat else "")
                         for n, j, cat in ringkas)
        if not ok:
            return messagebox.showinfo("Laporan", f"Digabung dari:\n{info}\n\nTidak ada belanja "
                                       "rombongan (bernomor stiker) pada periode ini.",
                                       parent=self.t_lap)
        messagebox.showinfo("Gabung selesai", f"Digabung dari:\n{info}", parent=self.t_lap)
        self._buka_pdf(path)

    def buat_pdf_marketing(self):
        sp = self._siap_pdf("Fee-Marketing")
        if not sp:
            return
        dari, sampai, path = sp
        pilih = self.v_fmark.get()
        if not pdf_marketing(dari, sampai, "" if pilih == "Semua" else pilih, self.S, path):
            return messagebox.showinfo("Laporan", "Tidak ada transaksi dengan marketing "
                                                  "pada periode ini.", parent=self.t_lap)
        self._buka_pdf(path)

    def tampil_laporan(self):
        tgl = self.v_tgl.get().strip()
        try:
            datetime.strptime(tgl, "%Y-%m-%d")
        except ValueError:
            return messagebox.showwarning("Laporan", "Format tanggal harus TTTT-BB-HH, "
                                                     "contoh 2026-12-09.")
        self.lap = ambil_laporan(tgl)
        self.txt.config(state="normal")
        self.txt.delete("1.0", "end")
        self.txt.insert("1.0", teks_laporan(self.lap, self.S, 42))
        self.txt.config(state="disabled")
        self.ltree.delete(*self.ltree.get_children())
        for t in self.lap["trx"]:
            self.ltree.insert("", "end", iid=t["no"],
                              values=(t["no"], t["waktu"][11:16], t["metode"], num(t["total"])))

    def cetak_laporan(self):
        if not self.lap:
            return
        data = INIT + teks(teks_laporan(self.lap, self.S, int(self.S["lebar"]))) + potong(self.S)
        try:
            kirim_raw(data, self.S["printer"])
        except Exception as e:
            messagebox.showerror("Printer bermasalah", str(e))

    def ekspor_laporan(self):
        if not self.lap:
            return
        path = filedialog.asksaveasfilename(defaultextension=".csv",
                                            initialfile=f"laporan_{self.lap['tgl']}.csv",
                                            filetypes=[("CSV", "*.csv")])
        if not path:
            return
        with open(path, "w", newline="", encoding="utf-8-sig") as fh:
            w = csv.writer(fh, delimiter=";")
            w.writerow(["no", "waktu", "metode", "kasir", "marketing", "rombongan", "no_stiker",
                        "kode", "nama", "harga", "qty", "subtotal"])
            for t in self.lap["trx"]:
                d = ambil_transaksi(t["no"])
                for it in d["items"]:
                    w.writerow([d["no"], d["waktu"], d["metode"], d["kasir"], d["marketing"],
                                d["rombongan"], d["no_stiker"], it["kode"], it["nama"],
                                it["harga"], it["qty"], it["harga"] * it["qty"]])
        messagebox.showinfo("Laporan", f"Tersimpan:\n{path}")

    def cetak_pilihan(self):
        s = self.ltree.selection()
        if s:
            d = ambil_transaksi(s[0])
            if d:
                self.cetak(d, buka_laci=False)

    # ------------------------------------------------------------ PENGATURAN
    def build_setting(self):
        f = ttk.Frame(self.t_set, padding=16)
        f.pack(anchor="nw")
        self.sv = {k: tk.StringVar(value=v) for k, v in self.S.items()}
        r = [0]

        def baris_form(label, widget):
            ttk.Label(f, text=label).grid(row=r[0], column=0, sticky="w", pady=(8, 0), padx=(0, 14))
            widget.grid(row=r[0], column=1, sticky="w", pady=(8, 0))
            r[0] += 1

        def petunjuk(teks_):  # catatan kecil rata kiri tepat di bawah isian
            ttk.Label(f, text=teks_, foreground=MUTED, font=("Segoe UI", 9)).grid(
                row=r[0], column=1, sticky="w")
            r[0] += 1

        for k, lbl in (("nama_toko", "Nama toko"), ("alamat", "Alamat"), ("kasir", "Nama kasir")):
            baris_form(lbl, ttk.Entry(f, textvariable=self.sv[k], width=40))
        self.cb_printer = ttk.Combobox(f, textvariable=self.sv["printer"], width=37,
                                       values=daftar_printer())
        baris_form("Printer", self.cb_printer)
        petunjuk("Kosong = printer default Windows")
        baris_form("Lebar struk", ttk.Combobox(f, textvariable=self.sv["lebar"],
                                               values=["32", "48"], width=8, state="readonly"))
        petunjuk("32 = kertas 58mm, 48 = kertas 80mm")
        baris_form("Struk kasir", ttk.Combobox(f, textvariable=self.sv["struk"], values=STRUK_MODE,
                                               width=18, state="readonly"))
        petunjuk("'Tanpa cetak' tetap membuka laci untuk tunai")
        baris_form("Batas bawah struk", ttk.Spinbox(f, from_=0, to=30,
                                                    textvariable=self.sv["bawah"], width=6))
        petunjuk("Jumlah baris kosong sebelum kertas dipotong")
        baris_form("Cash drawer", ttk.Combobox(f, textvariable=self.sv["laci"], values=LACI,
                                               width=18, state="readonly"))
        petunjuk("Laci tidak terbuka? Coba 'Pin 5'")
        baris_form("Fee marketing (%)", ttk.Entry(f, textvariable=self.sv["fee_marketing"], width=8))
        petunjuk("Standar bila barang tidak punya fee marketing sendiri (contoh 3)")
        baris_form("Barcode di struk", ttk.Checkbutton(
            f, text="Tampilkan angka barcode di samping nama barang",
            variable=self.sv["struk_barcode"], onvalue="1", offvalue="0"))
        petunjuk("Contoh: Banana Strudel 0006551")
        batas = (self.register(lambda t: len(t) <= 35), "%P")
        for i in (1, 2, 3):
            baris_form(f"Pesan {i}", ttk.Entry(f, textvariable=self.sv[f"pesan{i}"], width=40,
                                               validate="key", validatecommand=batas))
        petunjuk("Pesan di bawah struk, maksimal 35 karakter per baris")
        bf = ttk.Frame(f)
        bf.grid(row=r[0], column=0, columnspan=2, sticky="w", pady=16)
        ttk.Button(bf, text="Simpan pengaturan", command=self.simpan_setting).pack(side="left", padx=2)
        ttk.Button(bf, text="Tes buka laci", command=self.tes_laci).pack(side="left", padx=2)
        ttk.Button(bf, text="Tes cetak struk", command=self.tes_cetak).pack(side="left", padx=2)

    def simpan_setting(self):
        self.S = {k: v.get().strip() for k, v in self.sv.items()}
        save_settings(self.S)
        messagebox.showinfo("Pengaturan", "Tersimpan.")

    def tes_laci(self):
        self.simpan_setting_diam()
        if not perintah_laci(self.S):
            return messagebox.showinfo("Laci", "Pilih model laci dulu (bukan 'Tidak ada laci').")
        try:
            kirim_raw(INIT + perintah_laci(self.S), self.S["printer"])
        except Exception as e:
            messagebox.showerror("Printer bermasalah", str(e))

    def tes_cetak(self):
        self.simpan_setting_diam()
        d = dict(no="TES-0001", waktu=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                 items=[dict(kode="0006551", nama="Banana Strudel", harga=10000, qty=2)],
                 total=20000, bayar=50000, kembali=30000, metode="Tunai", kasir=self.S["kasir"])
        self.cetak(d, buka_laci=False)

    def simpan_setting_diam(self):
        self.S = {k: v.get().strip() for k, v in self.sv.items()}
        save_settings(self.S)


# ---------------------------------------------------------------- impor CSV
# Nama kolom yang dikenali (huruf besar/kecil tidak berpengaruh).
HEADER_ALIAS = {
    "kode": ("kode", "barcode", "kode barang", "kode produk", "sku"),
    "nama": ("nama", "nama barang", "nama produk"),
    "harga": ("harga jual", "harga", "jual"),
    "harga_beli": ("harga beli", "modal", "beli"),
    "fee_biro": ("fee biro",),
    "fee_marketing": ("fee marketing",),
    "stok": ("stok", "stock"),
    "supplier": ("supplier", "pemasok"),
    "kategori": ("kategori", "category"),
}


def _int_aman(s) -> int:
    """'48000' / '48.000' / 'Rp 48.000' / '48000.00' -> 48000"""
    s = str(s or "").strip().lower().replace("rp", "").replace(" ", "")
    if not s:
        return 0
    if re.fullmatch(r"-?\d+[.,]\d{1,2}", s):
        return int(round(float(s.replace(",", "."))))
    return -angka(s) if s.startswith("-") else angka(s)


def _persen(s):
    s = str(s or "").strip().replace("%", "").replace(",", ".")
    try:
        return float(s) if s else None
    except ValueError:
        return None


def _baca_teks(path: str) -> str:
    raw = open(path, "rb").read()
    for enc in ("utf-8-sig", "cp1252"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            pass
    return raw.decode("latin-1")


def baca_csv_produk(path: str) -> dict:
    """Baca CSV Data Barang (Barcode, Nama Barang, Harga Beli, Harga Jual, Fee Biro,
    Fee Marketing, Stok, Supplier, Kategori, Penginput) atau format lama
    (kode,nama,harga,stok). Belum menyentuh database."""
    teks_csv = _baca_teks(path)
    kepala = teks_csv.split("\n", 1)[0]
    delim = max(",;\t", key=kepala.count)
    rd = csv.DictReader(io.StringIO(teks_csv, newline=""), delimiter=delim)
    peta = {}
    for h in rd.fieldnames or []:
        norm = " ".join((h or "").lower().split())
        for k, alias in HEADER_ALIAS.items():
            if norm in alias and k not in peta:
                peta[k] = h
    if not all(k in peta for k in ("kode", "nama", "harga")):
        raise ValueError("Kolom wajib tidak ditemukan.\n\nButuh: Barcode (atau Kode), "
                         "Nama Barang, Harga Jual.\nKolom di file: "
                         + ", ".join(h for h in (rd.fieldnames or []) if h))

    rows, dilewati, bentrok, sama = {}, [], [], 0
    for row in rd:
        n = rd.line_num

        def ambil(k, row=row):
            return (row.get(peta[k]) or "").strip() if k in peta else ""

        raw_kode, nama = ambil("kode"), ambil("nama")
        if not any((v or "").strip() for v in row.values() if isinstance(v, str)):
            continue  # baris kosong
        if not raw_kode or not nama:
            dilewati.append(f"Baris {n}: kode atau nama kosong")
            continue
        # satu sel boleh berisi beberapa barcode: "0008093 / 0007621"
        parts = [p.strip() for p in re.split(r"\s*[/|]\s*", raw_kode) if p.strip()]
        kode = parts[0]
        harga = _int_aman(ambil("harga"))
        if harga <= 0:
            dilewati.append(f"Baris {n}: {kode} {nama} - harga jual 0, dilewati")
            continue
        item = dict(
            kode=kode, nama=nama, harga=harga, baris=n, alias=parts[1:],
            harga_beli=_int_aman(ambil("harga_beli")) if ambil("harga_beli") else None,
            fee_biro=_persen(ambil("fee_biro")),
            fee_marketing=_persen(ambil("fee_marketing")),
            stok=max(0, _int_aman(ambil("stok"))) if ambil("stok") else None,
            supplier=ambil("supplier") or None,
            kategori=ambil("kategori") or None)
        lama = rows.get(kode)
        if lama is None:
            rows[kode] = item
        elif lama["nama"] == nama and lama["harga"] == harga:
            sama += 1  # duplikat identik, cukup digabung
        else:
            bentrok.append(
                f"Baris {n}: barcode {kode} sudah ada di baris {lama['baris']} dengan data "
                f"berbeda ({lama['nama']} {num(lama['harga'])} vs {nama} {num(harga)}). "
                f"Dipakai baris pertama.")
    # barcode tambahan: tidak boleh sama dengan kode utama / dipakai dua barang
    dipakai = set(rows)
    for r in rows.values():
        bersih = []
        for a in r["alias"]:
            if a not in dipakai:
                dipakai.add(a)
                bersih.append(a)
        r["alias"] = bersih
    daftar = list(rows.values())
    return dict(rows=daftar, dilewati=dilewati, bentrok=bentrok, sama=sama,
                stok_ada=any((r["stok"] or 0) > 0 for r in daftar))


def impor_produk(data: dict, pakai_stok: bool, perbarui: bool):
    """Tulis hasil baca_csv_produk ke database. Return (baru, diperbarui, dilewati)."""
    sql = ("INSERT INTO produk(kode,nama,harga,stok,harga_beli,fee_biro,fee_marketing,"
           "supplier,kategori) VALUES(?,?,?,?,?,?,?,?,?) "
           "ON CONFLICT(kode) DO UPDATE SET nama=excluded.nama, harga=excluded.harga, "
           "harga_beli=COALESCE(excluded.harga_beli, produk.harga_beli), "
           "fee_biro=COALESCE(excluded.fee_biro, produk.fee_biro), "
           "fee_marketing=COALESCE(excluded.fee_marketing, produk.fee_marketing), "
           "supplier=COALESCE(excluded.supplier, produk.supplier), "
           "kategori=COALESCE(excluded.kategori, produk.kategori)"
           + (", stok=excluded.stok" if pakai_stok else ""))
    baru = ubah = lewat = 0
    with conn() as c:
        ada = {r[0] for r in c.execute("SELECT kode FROM produk")}
        for r in data["rows"]:
            if r["kode"] in ada:
                if not perbarui:
                    lewat += 1
                    continue
                ubah += 1
            else:
                baru += 1
            c.execute(sql, (r["kode"], r["nama"], r["harga"],
                            r["stok"] if pakai_stok else None, r["harga_beli"],
                            r["fee_biro"], r["fee_marketing"], r["supplier"], r["kategori"]))
            for a in r["alias"]:
                if a not in ada:
                    c.execute("INSERT OR REPLACE INTO barcode_alias(barcode,kode) VALUES(?,?)",
                              (a, r["kode"]))
    return baru, ubah, lewat


# ------------------------------------------- gabung kasir.db dari beberapa komputer
@contextmanager
def pakai_db(path):
    """Sementara arahkan aplikasi ke file database lain."""
    global DB_PATH
    lama, DB_PATH = DB_PATH, path
    try:
        yield
    finally:
        DB_PATH = lama


def _salin_data(s, c, awal: str) -> int:
    """Salin transaksi, item, retur, produk dan stiker dari koneksi sumber `s` ke tujuan `c`.
    Nomor struk/retur diberi awalan (K1-, K2-, ...) supaya tidak bentrok antar komputer."""
    peta_trx, n = {}, 0
    for t in s.execute("SELECT * FROM transaksi ORDER BY id"):
        cur = c.execute(
            "INSERT INTO transaksi(no,waktu,total,bayar,kembali,metode,kasir,marketing,"
            "rombongan,no_stiker,diskon,ppn) VALUES(?,?,?,?,?,?,?,?,?,?,?,?)",
            (awal + t["no"], t["waktu"], t["total"], t["bayar"], t["kembali"], t["metode"],
             t["kasir"], t["marketing"], t["rombongan"], t["no_stiker"], t["diskon"], t["ppn"]))
        peta_trx[t["id"]] = cur.lastrowid
        n += 1
    for i in s.execute("SELECT * FROM item ORDER BY id"):
        if i["trx_id"] in peta_trx:
            c.execute("INSERT INTO item(trx_id,kode,nama,harga,qty,fee_biro,fee_marketing) "
                      "VALUES(?,?,?,?,?,?,?)",
                      (peta_trx[i["trx_id"]], i["kode"], i["nama"], i["harga"], i["qty"],
                       i["fee_biro"], i["fee_marketing"]))
    peta_ret = {}
    for r in s.execute("SELECT * FROM retur ORDER BY id"):
        cur = c.execute(
            "INSERT INTO retur(no,waktu,trx_no,metode,kasir,total,alasan,no_stiker,rombongan,"
            "marketing) VALUES(?,?,?,?,?,?,?,?,?,?)",
            (awal + r["no"], r["waktu"], awal + r["trx_no"] if r["trx_no"] else r["trx_no"],
             r["metode"], r["kasir"], r["total"], r["alasan"], r["no_stiker"], r["rombongan"],
             r["marketing"]))
        peta_ret[r["id"]] = cur.lastrowid
    for ri in s.execute("SELECT * FROM retur_item ORDER BY id"):
        if ri["retur_id"] in peta_ret:
            c.execute("INSERT INTO retur_item(retur_id,item_id,kode,nama,harga,qty,fee_biro,"
                      "fee_marketing) VALUES(?,?,?,?,?,?,?,?)",
                      (peta_ret[ri["retur_id"]], None, ri["kode"], ri["nama"], ri["harga"],
                       ri["qty"], ri["fee_biro"], ri["fee_marketing"]))
    # data pendukung: yang pertama ditemukan dipakai, sisanya diabaikan
    for p in s.execute("SELECT kode,nama,harga,stok,harga_beli,fee_biro,fee_marketing,"
                       "supplier,kategori FROM produk"):
        c.execute("INSERT OR IGNORE INTO produk(kode,nama,harga,stok,harga_beli,fee_biro,"
                  "fee_marketing,supplier,kategori) VALUES(?,?,?,?,?,?,?,?,?)", tuple(p))
    for a in s.execute("SELECT barcode,kode FROM barcode_alias"):
        c.execute("INSERT OR IGNORE INTO barcode_alias(barcode,kode) VALUES(?,?)", tuple(a))
    for k in s.execute("SELECT tanggal,no,rombongan,marketing FROM stiker"):
        c.execute("INSERT OR IGNORE INTO stiker(tanggal,no,rombongan,marketing) VALUES(?,?,?,?)",
                  tuple(k))
    return n


def gabung_db(sumber: list, tujuan: str) -> list:
    """Gabungkan kasir.db dari beberapa komputer kasir menjadi satu database baru `tujuan`.
    File sumber TIDAK diubah (dikerjakan pada salinan). File yang isinya persis sama
    (terpilih dua kali) hanya dihitung sekali.
    Return [(nama_file, jumlah_transaksi, catatan), ...]."""
    if os.path.exists(tujuan):
        os.remove(tujuan)
    with pakai_db(tujuan):
        init_db()
    ringkas, sudah = [], set()
    tmp = tempfile.mkdtemp(prefix="gabung_")
    try:
        for i, src in enumerate(sumber, 1):
            with open(src, "rb") as fh:
                isi = fh.read()
            sidik = hashlib.sha1(isi).hexdigest()
            if sidik in sudah:
                ringkas.append((os.path.basename(src), 0, "isi sama dengan file sebelumnya, dilewati"))
                continue
            sudah.add(sidik)
            salin = os.path.join(tmp, f"k{i}.db")
            with open(salin, "wb") as fh:
                fh.write(isi)
            with pakai_db(salin):
                init_db()  # naikkan skema bila file berasal dari versi lama
            s = sqlite3.connect(salin)
            s.row_factory = sqlite3.Row
            try:
                with pakai_db(tujuan), conn() as c:
                    n = _salin_data(s, c, f"K{i}-")
            finally:
                s.close()
            ringkas.append((os.path.basename(src), n, ""))
    finally:
        for f in os.listdir(tmp):
            try:
                os.remove(os.path.join(tmp, f))
            except OSError:
                pass
        try:
            os.rmdir(tmp)
        except OSError:
            pass
    return ringkas


if __name__ == "__main__":
    App().mainloop()
