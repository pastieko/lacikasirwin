"""
KASIR PRO - aplikasi kasir offline untuk Windows
Fitur: produk & barcode, impor Data Barang CSV, marketing/rombongan/stiker, stok, metode bayar, cetak struk, buka laci otomatis
       (hanya tunai), laporan harian, log pembukaan laci manual.

Install:  pip install pywin32
Jalankan: python kasir_pro.py
Data tersimpan di file kasir.db (satu folder dengan aplikasi).
"""
import csv
import io
import os
import re
import sqlite3
import sys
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
    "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"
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


def teks(s: str) -> bytes:
    return s.encode("cp437", errors="replace")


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


def simpan_transaksi(cart, total, bayar, kembali, metode, kasir,
                     marketing="", rombongan="", no_stiker=""):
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
            "marketing,rombongan,no_stiker) VALUES(?,?,?,?,?,?,?,?,?,?)",
            (no, waktu, total, bayar, kembali, metode, kasir, marketing, rombongan, no_stiker))
        tid = cur.lastrowid
        for it in cart:
            c.execute("INSERT INTO item(trx_id,kode,nama,harga,qty) VALUES(?,?,?,?,?)",
                      (tid, it["kode"], it["nama"], it["harga"], it["qty"]))
            c.execute("UPDATE produk SET stok = stok - ? WHERE kode=? AND stok IS NOT NULL",
                      (it["qty"], it["kode"]))
    return dict(no=no, waktu=waktu, items=[dict(i) for i in cart], total=total,
                bayar=bayar, kembali=kembali, metode=metode, kasir=kasir,
                marketing=marketing, rombongan=rombongan, no_stiker=no_stiker)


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
                rombongan=t["rombongan"] or "", no_stiker=t["no_stiker"] or "")


def daftar_marketing():
    with conn() as c:
        return [r[0] for r in c.execute(
            "SELECT DISTINCT marketing FROM transaksi WHERE marketing<>'' ORDER BY marketing")]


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
    return dict(tgl=tgl, trx=trx, per=per, top=top, laci=laci,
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
        for ln in textwrap.wrap(it["nama"], L) or [""]:
            out += teks(ln + "\n")
        out += teks(baris(f"  {it['qty']} x {num(it['harga'])}", num(it["qty"] * it["harga"]), L))
    out += teks(garis)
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
    s += baris("Total penjualan", rp(lap["omzet"]), L) + g
    s += "Per metode bayar:\n"
    tunai = 0
    for p in lap["per"]:
        s += baris(f" {p['metode']} ({p['n']}x)", rp(p["t"]), L)
        if p["metode"] == "Tunai":
            tunai = p["t"]
    s += g + baris("Tunai masuk laci", rp(tunai), L)
    s += baris("Laci dibuka manual", f"{lap['laci']}x", L) + g
    s += "Barang terlaris:\n"
    for t in lap["top"]:
        nm = t["nama"][: max(8, L - 10)]
        s += baris(f" {nm}", f"{t['q']}x", L)
    if not lap["top"]:
        s += " -\n"
    return s


# ---------------------------------------------------------------- aplikasi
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
        self.t_lap, self.t_set = ttk.Frame(nb), ttk.Frame(nb)
        for f, n in ((self.t_kasir, "Kasir"), (self.t_produk, "Produk"),
                     (self.t_lap, "Laporan"), (self.t_set, "Pengaturan")):
            nb.add(f, text=f"  {n}  ")
        self.build_kasir()
        self.build_produk()
        self.build_laporan()
        self.build_setting()
        self.bind("<F2>", lambda e: self.e_kode.focus_set())
        self.bind("<F9>", lambda e: self.bayar())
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
        self.e_kode = ttk.Entry(top, font=("Segoe UI", 15))
        self.e_kode.pack(fill="x")
        self.e_kode.bind("<Return>", self.tambah)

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

        inf = ttk.LabelFrame(f, text="Info penjualan (opsional)", padding=6)
        inf.grid(row=3, column=0, sticky="ew", padx=8, pady=(0, 8))
        self.v_marketing, self.v_rombongan, self.v_stiker = (
            tk.StringVar(), tk.StringVar(), tk.StringVar())
        ttk.Label(inf, text="Marketing").grid(row=0, column=0, sticky="w", padx=4)
        ttk.Label(inf, text="Rombongan").grid(row=0, column=1, sticky="w", padx=4)
        ttk.Label(inf, text="No. stiker").grid(row=0, column=2, sticky="w", padx=4)
        self.cb_marketing = ttk.Combobox(inf, textvariable=self.v_marketing, width=20,
                                         values=daftar_marketing())
        self.cb_marketing.grid(row=1, column=0, padx=4)
        e_romb = ttk.Entry(inf, textvariable=self.v_rombongan, width=26)
        e_romb.grid(row=1, column=1, padx=4)
        e_stk = ttk.Entry(inf, textvariable=self.v_stiker, width=12)
        e_stk.grid(row=1, column=2, padx=4)
        for w in (self.cb_marketing, e_romb, e_stk):
            w.bind("<Return>", lambda e: self.e_kode.focus_set())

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
        self.v_bayar.trace_add("write", self.hitung)
        qb = ttk.Frame(side)
        qb.pack(fill="x", pady=4)
        ttk.Button(qb, text="Uang pas", command=self.uang_pas).pack(side="left", padx=1)
        for n in (50000, 100000):
            ttk.Button(qb, text=f"{n // 1000}rb",
                       command=lambda n=n: self.v_bayar.set(str(n))).pack(side="left", padx=1)
        self.lbl_kembali = ttk.Label(side, text="Kembalian: Rp 0", font=("Segoe UI", 15, "bold"))
        self.lbl_kembali.pack(anchor="w", pady=8)
        ttk.Button(side, text="BAYAR  [F9]", command=self.bayar,
                   style="Aksen.TButton").pack(fill="x", ipady=10, pady=4)
        ttk.Button(side, text="Cetak ulang struk terakhir",
                   command=self.cetak_ulang).pack(fill="x", pady=2)
        ttk.Button(side, text="Buka laci (manual)",
                   command=self.laci_manual).pack(fill="x", pady=2)
        self.lbl_last = ttk.Label(side, text="", foreground=HIJAU,
                                  font=("Segoe UI", 12, "bold"), wraplength=240)
        self.lbl_last.pack(anchor="w", pady=10)

    def total(self):
        return sum(i["harga"] * i["qty"] for i in self.cart)

    def refresh(self):
        self.tree.delete(*self.tree.get_children())
        for i, it in enumerate(self.cart):
            self.tree.insert("", "end", iid=str(i), values=(
                it["nama"], num(it["harga"]), it["qty"], num(it["harga"] * it["qty"])))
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

    def tambah(self, *_):
        txt = self.e_kode.get().strip()
        if not txt:
            return
        qty = 1
        if "*" in txt:
            a, b = txt.split("*", 1)
            if a.strip().isdigit() and int(a) > 0:
                qty, txt = int(a), b.strip()
        hasil = cari_produk(txt)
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
            self.cart.append(dict(kode=r["kode"], nama=r["nama"], harga=r["harga"], qty=qty))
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
            del self.cart[i]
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
        if not self.cart:
            return messagebox.showwarning("Kasir", "Belum ada barang.")
        total, metode = self.total(), self.metode.get()
        if metode == "Tunai":
            bayar = angka(self.v_bayar.get())
            if bayar < total:
                return messagebox.showwarning("Kasir", "Uang diterima kurang.")
        else:
            bayar = total
        try:
            d = simpan_transaksi(self.cart, total, bayar, bayar - total, metode, self.S["kasir"],
                                 self.v_marketing.get().strip().upper(),
                                 self.v_rombongan.get().strip().upper(),
                                 self.v_stiker.get().strip())
        except ValueError as e:
            return messagebox.showwarning("Stok", str(e))
        self.last = d
        self.cart = []
        self.v_bayar.set("")
        for v in (self.v_marketing, self.v_rombongan, self.v_stiker):
            v.set("")
        self.cb_marketing.config(values=daftar_marketing())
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
                "Gunakan 'Buka laci (manual)' dan 'Cetak ulang struk terakhir'.")

    def cetak_ulang(self):
        if not self.last:
            return messagebox.showinfo("Kasir", "Belum ada transaksi.")
        self.cetak(self.last, buka_laci=False)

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
                                           ("harga", "Harga", 10), ("stok", "Stok (kosong = tak dilacak)", 10))):
            ttk.Label(fr, text=lbl).grid(row=0, column=col, sticky="w", padx=4)
            ttk.Entry(fr, textvariable=self.pv[k], width=w).grid(row=1, column=col, padx=4)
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
            self.pv["harga"].set(str(r["harga"]))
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
        rows = (("nama_toko", "Nama toko"), ("alamat", "Alamat"), ("kasir", "Nama kasir"))
        r = 0
        for k, lbl in rows:
            ttk.Label(f, text=lbl).grid(row=r, column=0, sticky="w", pady=4)
            ttk.Entry(f, textvariable=self.sv[k], width=40).grid(row=r, column=1, sticky="w")
            r += 1
        ttk.Label(f, text="Printer").grid(row=r, column=0, sticky="w", pady=4)
        self.cb_printer = ttk.Combobox(f, textvariable=self.sv["printer"], width=37,
                                       values=daftar_printer())
        self.cb_printer.grid(row=r, column=1, sticky="w")
        ttk.Label(f, text="(kosong = printer default Windows)").grid(row=r, column=2, padx=6)
        r += 1
        ttk.Label(f, text="Lebar struk").grid(row=r, column=0, sticky="w", pady=4)
        ttk.Combobox(f, textvariable=self.sv["lebar"], values=["32", "48"], width=8,
                     state="readonly").grid(row=r, column=1, sticky="w")
        ttk.Label(f, text="32 = kertas 58mm, 48 = kertas 80mm").grid(row=r, column=2, padx=6)
        r += 1
        ttk.Label(f, text="Struk kasir").grid(row=r, column=0, sticky="w", pady=4)
        ttk.Combobox(f, textvariable=self.sv["struk"], values=STRUK_MODE, width=18,
                     state="readonly").grid(row=r, column=1, sticky="w")
        ttk.Label(f, text="'Tanpa cetak' tetap membuka laci untuk tunai").grid(row=r, column=2, padx=6)
        r += 1
        ttk.Label(f, text="Batas bawah struk").grid(row=r, column=0, sticky="w", pady=4)
        ttk.Spinbox(f, from_=0, to=30, textvariable=self.sv["bawah"], width=6).grid(
            row=r, column=1, sticky="w")
        ttk.Label(f, text="baris kosong sebelum kertas dipotong").grid(row=r, column=2, padx=6)
        r += 1
        ttk.Label(f, text="Cash drawer").grid(row=r, column=0, sticky="w", pady=4)
        ttk.Combobox(f, textvariable=self.sv["laci"], values=LACI, width=18,
                     state="readonly").grid(row=r, column=1, sticky="w")
        ttk.Label(f, text="laci tidak terbuka? coba 'Pin 5'").grid(row=r, column=2, padx=6)
        r += 1
        batas = (self.register(lambda t: len(t) <= 35), "%P")
        for i in (1, 2, 3):
            ttk.Label(f, text=f"Pesan {i}").grid(row=r, column=0, sticky="w", pady=4)
            ttk.Entry(f, textvariable=self.sv[f"pesan{i}"], width=40, validate="key",
                      validatecommand=batas).grid(row=r, column=1, sticky="w")
            ttk.Label(f, text="(maks. 35 karakter)").grid(row=r, column=2, padx=6)
            r += 1
        bf = ttk.Frame(f)
        bf.grid(row=r, column=0, columnspan=3, sticky="w", pady=14)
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
                 items=[dict(kode="x", nama="Barang contoh", harga=10000, qty=2)],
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


if __name__ == "__main__":
    App().mainloop()
