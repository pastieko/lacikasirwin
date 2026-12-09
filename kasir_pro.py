"""
KASIR PRO - aplikasi kasir offline untuk Windows
Fitur: produk & barcode, stok, metode bayar, cetak struk, buka laci otomatis
       (hanya tunai), laporan harian, log pembukaan laci manual.

Install:  pip install pywin32
Jalankan: python kasir_pro.py
Data tersimpan di file kasir.db (satu folder dengan aplikasi).
"""
import csv
import os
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
    "nama_toko": "TOKO CONTOH",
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
        rows = c.execute("SELECT * FROM produk WHERE nama LIKE ? ORDER BY nama LIMIT 30",
                         (f"%{txt}%",)).fetchall()
    return [dict(r) for r in rows]


def simpan_transaksi(cart, total, bayar, kembali, metode, kasir):
    """Simpan transaksi + kurangi stok dalam satu transaksi database."""
    waktu = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with conn() as c:
        for it in cart:  # cek stok dulu
            r = c.execute("SELECT stok FROM produk WHERE kode=?", (it["kode"],)).fetchone()
            if r is not None and r["stok"] is not None and r["stok"] < it["qty"]:
                raise ValueError(f"Stok '{it['nama']}' tinggal {r['stok']}.")
        n = c.execute("SELECT COUNT(*) FROM transaksi WHERE substr(waktu,1,10)=?",
                      (waktu[:10],)).fetchone()[0] + 1
        no = f"{waktu[2:4]}{waktu[5:7]}{waktu[8:10]}-{n:04d}"
        cur = c.execute(
            "INSERT INTO transaksi(no,waktu,total,bayar,kembali,metode,kasir) "
            "VALUES(?,?,?,?,?,?,?)", (no, waktu, total, bayar, kembali, metode, kasir))
        tid = cur.lastrowid
        for it in cart:
            c.execute("INSERT INTO item(trx_id,kode,nama,harga,qty) VALUES(?,?,?,?,?)",
                      (tid, it["kode"], it["nama"], it["harga"], it["qty"]))
            c.execute("UPDATE produk SET stok = stok - ? WHERE kode=? AND stok IS NOT NULL",
                      (it["qty"], it["kode"]))
    return dict(no=no, waktu=waktu, items=[dict(i) for i in cart], total=total,
                bayar=bayar, kembali=kembali, metode=metode, kasir=kasir)


def ambil_transaksi(no):
    with conn() as c:
        t = c.execute("SELECT * FROM transaksi WHERE no=?", (no,)).fetchone()
        if not t:
            return None
        items = [dict(r) for r in c.execute(
            "SELECT kode,nama,harga,qty FROM item WHERE trx_id=?", (t["id"],))]
    return dict(no=t["no"], waktu=t["waktu"], items=items, total=t["total"],
                bayar=t["bayar"], kembali=t["kembali"], metode=t["metode"],
                kasir=t["kasir"])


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
    out += teks(f"No   : {d['no']}\n")
    out += teks(f"Waktu: {d['waktu'][8:10]}/{d['waktu'][5:7]}/{d['waktu'][:4]} {d['waktu'][11:16]}\n")
    out += teks(f"Kasir: {d['kasir']}\n") + teks(garis)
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
        st = ttk.Style(self)
        st.configure("Treeview", rowheight=28, font=("Segoe UI", 11))
        st.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"))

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

        side = ttk.Frame(f, padding=10)
        side.grid(row=0, column=1, rowspan=3, sticky="nsew")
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
        ttk.Button(side, text="BAYAR  [F9]", command=self.bayar).pack(fill="x", ipady=10, pady=4)
        ttk.Button(side, text="Cetak ulang struk terakhir",
                   command=self.cetak_ulang).pack(fill="x", pady=2)
        ttk.Button(side, text="Buka laci (manual)",
                   command=self.laci_manual).pack(fill="x", pady=2)
        self.lbl_last = ttk.Label(side, text="", foreground="#0a7d2c",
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
        lb = tk.Listbox(win, width=55, height=min(len(rows), 12), font=("Segoe UI", 11))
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
            d = simpan_transaksi(self.cart, total, bayar, bayar - total, metode, self.S["kasir"])
        except ValueError as e:
            return messagebox.showwarning("Stok", str(e))
        self.last = d
        self.cart = []
        self.v_bayar.set("")
        self.metode.set("Tunai")
        self.ganti_metode()
        self.refresh()
        self.lbl_last.config(text=f"{d['no']}\nKembalian: {rp(d['kembali'])}"
                             if metode == "Tunai" else f"{d['no']} ({metode}) selesai")
        self.proses_struk(d, metode == "Tunai")
        self.e_kode.focus_set()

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
        ttk.Label(top, text="Cari:").pack(side="left")
        self.v_cari = tk.StringVar()
        self.v_cari.trace_add("write", lambda *_: self.muat_produk())
        ttk.Entry(top, textvariable=self.v_cari, width=30).pack(side="left", padx=6)
        ttk.Button(top, text="Impor dari CSV", command=self.impor_csv).pack(side="right")

        tf = ttk.Frame(f)
        tf.pack(fill="both", expand=True, padx=8)
        self.ptree = ttk.Treeview(tf, columns=("kode", "nama", "harga", "stok"),
                                  show="headings", selectmode="browse")
        for c, t, w, a in (("kode", "Kode / Barcode", 150, "w"), ("nama", "Nama", 320, "w"),
                           ("harga", "Harga", 100, "e"), ("stok", "Stok", 70, "center")):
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
                             "ORDER BY nama LIMIT 500", (q, q)).fetchall()
        for r in rows:
            self.ptree.insert("", "end", iid=r["kode"], values=(
                r["kode"], r["nama"], num(r["harga"]), "" if r["stok"] is None else r["stok"]))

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
            c.execute("INSERT OR REPLACE INTO produk(kode,nama,harga,stok) VALUES(?,?,?,?)",
                      (kode, nama, harga, stok))
        self.form_baru()
        self.muat_produk()

    def hapus_produk(self):
        kode = self.pv["kode"].get().strip()
        if kode and messagebox.askyesno("Produk", f"Hapus produk '{kode}'?\n"
                                                  "(Riwayat transaksi tetap aman.)"):
            with conn() as c:
                c.execute("DELETE FROM produk WHERE kode=?", (kode,))
            self.form_baru()
            self.muat_produk()

    def impor_csv(self):
        path = filedialog.askopenfilename(title="Pilih file CSV (kolom: kode,nama,harga,stok)",
                                          filetypes=[("CSV", "*.csv"), ("Semua file", "*.*")])
        if not path:
            return
        try:
            n = impor_produk_csv(path)
        except Exception as e:
            return messagebox.showerror("Impor gagal", str(e))
        self.muat_produk()
        messagebox.showinfo("Impor", f"{n} produk berhasil diimpor.")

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
        self.txt = tk.Text(pan, width=44, font=("Consolas", 10), state="disabled")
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
            w.writerow(["no", "waktu", "metode", "kasir", "kode", "nama", "harga", "qty", "subtotal"])
            for t in self.lap["trx"]:
                d = ambil_transaksi(t["no"])
                for it in d["items"]:
                    w.writerow([d["no"], d["waktu"], d["metode"], d["kasir"], it["kode"],
                                it["nama"], it["harga"], it["qty"], it["harga"] * it["qty"]])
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


def impor_produk_csv(path: str) -> int:
    """Impor CSV dengan header: kode,nama,harga,stok (pemisah , atau ;)."""
    with open(path, encoding="utf-8-sig", newline="") as fh:
        sample = fh.read(2048)
        fh.seek(0)
        delim = ";" if sample.count(";") > sample.count(",") else ","
        rd = csv.DictReader(fh, delimiter=delim)
        rd.fieldnames = [(h or "").strip().lower() for h in (rd.fieldnames or [])]
        if "kode" not in rd.fieldnames or "nama" not in rd.fieldnames:
            raise ValueError("Header CSV harus berisi kolom: kode, nama, harga, stok")
        n = 0
        with conn() as c:
            for row in rd:
                kode, nama = (row.get("kode") or "").strip(), (row.get("nama") or "").strip()
                if not kode or not nama:
                    continue
                stok = (row.get("stok") or "").strip()
                c.execute("INSERT OR REPLACE INTO produk(kode,nama,harga,stok) VALUES(?,?,?,?)",
                          (kode, nama, angka(row.get("harga") or "0"), angka(stok) if stok else None))
                n += 1
    return n


if __name__ == "__main__":
    App().mainloop()
