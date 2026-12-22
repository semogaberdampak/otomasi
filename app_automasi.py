import os
import re
import sys
import json
import time
import queue
import socket
import ctypes
import threading
import contextlib
from types import SimpleNamespace
import tkinter as tk
from datetime import datetime
from tkinter import ttk, messagebox, filedialog
import pyautogui
from versi import __versi__
from pembaruan import cek_versi_terbaru

# Pembaca baris tabel aplikasi Java (metode clipboard Ctrl+C).
# Dipakai untuk memeriksa tanggal transaksi dan mendeteksi halaman baru.
try:
    import pembaca_layar
except Exception:  # pyperclip belum terpasang / file pendamping hilang
    pembaca_layar = None

# pyautogui.locateOnScreen(confidence=...) hanya bekerja bila OpenCV terpasang.
# Saat .exe dibangun, cv2/numpy wajib ikut dibundel (lihat AutomasiNota.spec).
try:
    import cv2  # noqa: F401  (dipakai tidak langsung oleh pyautogui)

    OPENCV_TERSEDIA = True
except Exception:
    OPENCV_TERSEDIA = False

# Konversi nota A4 -> kertas thermal (tab Bulk Print Thermal).
try:
    import konversi_thermal
except Exception:  # pymupdf belum terpasang
    konversi_thermal = None

# Input stok opname konsinyasi (dulu aplikasi terpisah di input-SO.zip).
try:
    import isi_stok_opname
except Exception:  # file pendamping tidak ditemukan
    isi_stok_opname = None

# Input lewat form Input Kredit (duplikat isi_stok_opname.py, alur produk beda).
try:
    import isi_input_kredit
except Exception:  # file pendamping tidak ditemukan
    isi_input_kredit = None

# Ekspor log CSV hasil input (konsi/kredit) menjadi file Excel.
try:
    import log_x_xlsx
except Exception:  # file pendamping tidak ditemukan
    log_x_xlsx = None

# Konversi tabel PDF ke Excel (tab Pengaturan).
try:
    import pdf_ke_excel
except Exception:  # pymupdf/openpyxl belum terpasang
    pdf_ke_excel = None

# Import DateEntry dari library tkcalendar
try:
    from tkcalendar import DateEntry
except ImportError:
    messagebox.showerror(
        "Library Kurang", 
        "Library 'tkcalendar' belum terinstal.\n\nJalankan perintah ini di CMD:\npip install tkcalendar"
    )

# =========================================================
# PERIHAL KEAMANAN (FAILSAFE)
# Geser kursor mouse secara cepat ke pojok KIRI-ATAS layar
# untuk menghentikan program secara paksa jika terjadi kendala.
# =========================================================
pyautogui.FAILSAFE = True

# Folder kerja: saat dijalankan sebagai .exe, pengaturan/log/gambar dibaca
# dari folder .exe; saat dijalankan sebagai skrip, dari folder skrip.
if getattr(sys, "frozen", False):
    FOLDER_APP = os.path.dirname(sys.executable)
else:
    FOLDER_APP = os.path.dirname(os.path.abspath(__file__))


# Paket yang versinya dicatat di log agar masalah di komputer pengguna mudah
# ditelusuri. Nama kiri = nama paket pip, kanan = nama yang ditampilkan.
PAKET_DIPANTAU = (
    ("pyautogui", "PyAutoGUI"),
    ("pymupdf", "PyMuPDF"),
    ("opencv-python", "OpenCV"),
    ("tkcalendar", "tkcalendar"),
)


def versi_paket(nama):
    """Versi paket terpasang; 'tidak terpasang' bila tidak ditemukan."""
    try:
        from importlib.metadata import version

        return version(nama)
    except Exception:
        return "tidak terpasang"


def ringkasan_dependensi():
    """Satu baris ringkasan versi paket penting untuk log."""
    return ", ".join(
        f"{label} {versi_paket(paket)}" for paket, label in PAKET_DIPANTAU
    )


def jalur_berkas(nama):
    """Cari berkas di folder kerja; bila tidak ada, pakai bawaan di dalam .exe."""
    jalur = os.path.join(FOLDER_APP, nama)
    if os.path.exists(jalur):
        return jalur
    bawaan = os.path.join(getattr(sys, "_MEIPASS", FOLDER_APP), nama)
    return bawaan if os.path.exists(bawaan) else jalur


NAMA_FILE_PENGATURAN = jalur_berkas("pengaturan.json")
NAMA_FILE_PROGRES = jalur_berkas("progres_automasi.json")
NAMA_FILE_LOG = jalur_berkas("automasi.log")

# Pengaturan bawaan. Bisa diubah lewat 'pengaturan.json'.
PENGATURAN_BAWAAN = {
    # Jumlah baris transaksi dalam satu halaman tabel Takom.
    # Halaman aplikasi memuat maksimal 20 baris transaksi.
    "transaksi_per_halaman": 20,
    # Tingkat keyakinan pencocokan gambar tombol (0.0 - 1.0).
    "confidence_gambar": 0.8,
    # Berapa kali tombol dicari ulang sebelum dianggap tidak ada.
    "percobaan_deteksi": 3,
    # Jeda (detik) setelah klik tombol NEXT sebelum lanjut.
    "jeda_setelah_next": 2.5,
    # Lama hitung mundur sebelum otomatisasi mulai (detik).
    "hitung_mundur": 5,
    # Simpan catatan aktivitas ke automasi.log.
    "simpan_log_file": True,
    # Simpan screenshot saat tombol gagal ditemukan.
    "simpan_screenshot_gagal": True,
    # Batas waktu (detik) menunggu tombol muncul di layar.
    "timeout_tombol": 20,
    # Batas waktu (detik) menunggu jendela/dialog baru muncul.
    "timeout_jendela": 20,
    # Batas waktu (detik) menunggu dialog/jendela tertutup.
    "timeout_tutup_jendela": 10,
    # Berapa kali satu transaksi diulang bila gagal.
    "retry_transaksi": 2,
    # Jeda (detik) memberi waktu aplikasi Java pulih sebelum diulang.
    "jeda_pemulihan": 30,
    # Jeda (detik) setelah dialog terdeteksi sebelum mulai mengetik.
    "jeda_dialog_siap": 0.6,
    # Faktor pengali jeda dari slider 'Kecepatan Respon' (0.3 = sangat cepat).
    "kecepatan_respon": 0.6,
    # Jendela aplikasi selalu di depan jendela lain (tab Pengaturan).
    "always_on_top": True,
    # --- Tab Bulk Print Thermal ---
    "thermal": {
        # Lebar kertas thermal (mm) dan ukuran font (pt) hasil konversi.
        "lebar_mm": 80,
        "font_size": 9,
        # Judul tebal di paling atas (kosong = ikut PDF / bawaan modul).
        "judul": "PT KANISIUS TAMAN KOMUNIKASI",
        # Nama toko tambahan di bawah kop (kosongkan bila tidak perlu).
        "nama_toko": "Toko Rohani - TAKOM SANTO ANTONIUS",
        # Alamat/email/web/telepon cabang. Kosong = ikut data PDF nota.
        # Beberapa baris alamat dipisah '|' atau baris baru.
        "alamat": "",
        "email": "",
        "web": "",
        "telp": "",
        # Label kolom data nota.
        "label_no": "No.",
        "label_tgl": "Tgl.",
        "label_kasir": "Kasir",
        "label_cust": "Cust.",
        "label_telepon": "WA :",
        # Label baris total pembayaran.
        "label_total": "Total",
        "label_bayar": "Bayar",
        "label_kembali": "Kembali",
        # Baris keterangan pembayaran sebelum footer (kosongkan bila tidak perlu).
        "footer_edc": "EDC BCA TAKOM",
        # Dipakai bila ada kembalian (pembayaran tunai).
        "footer_cash": "CASH",
        # Ucapan penutup (boleh dikosongkan).
        "footer_1": "Terima Kasih Atas Kunjungan Anda",
        "footer_2": "Barang yang sudah dibeli",
        "footer_3": "tidak dapat ditukar/dikembalikan",
        # Nama kasir; kosong = pakai nama operator dari cap cetak PDF.
        "kasir": "",
        # Padanan nama operator PDF -> kode kasir di nota thermal.
        "peta_kasir": {"Stephanus Edward Saputro": "2341"},
        # Folder hasil konversi; kosong = subfolder 'thermal' di samping PDF asal.
        "folder_hasil": "",
        # Cetak otomatis ke printer default setelah konversi.
        "cetak_setelah_konversi": True,
        # Simpan PDF thermal ke disk. False = konversi di memori lalu langsung
        # dikirim ke antrean cetak tanpa menyimpan berkas.
        "simpan_pdf_thermal": True,
        # Nama printer tujuan; kosong = printer default Windows.
        "nama_printer": "",
        # Jeda (detik) antar dokumen saat mencetak berurutan.
        "jeda_antar_cetak": 2,
        # Ketebalan huruf saat dicetak (0 = normal, 1-3 makin tebal).
        "ketebalan_cetak": 0,
    },
    # Cek judul jendela sebelum mengetik (mencegah ketikan masuk ke jendela salah).
    "cek_jendela": True,
    # Verifikasi berkas PDF di folder tujuan.
    "verifikasi_file": True,
    # Folder tujuan penyimpanan PDF. Dipilih lewat dialog saat menekan
    # 'MULAI OTOMATISASI'; nilai terakhir dipakai sebagai pilihan awal.
    "folder_pdf": "",
    # Ingat folder penyimpanan per tanggal ("2026-10-01": "D:\\Laporan").
    "folder_pdf_per_tanggal": {},
    # Nomor transaksi awal & akhir terakhir, dipakai lagi saat aplikasi dibuka.
    "no_transaksi_awal": 1,
    "no_transaksi_akhir": 10,
    # True = dialog folder selalu muncul walau folder tanggal itu sudah diingat.
    "tanya_folder_setiap_kali": False,
}


# Susunan field pada jendela "Editor Format" tab Bulk Print Dokumen.
# (kunci di pengaturan.json, label, jenis widget)
SKEMA_EDITOR_THERMAL = (
    (
        "Kop Nota",
        (
            ("judul", "Judul tebal (dicetak huruf besar)", "entry"),
            ("nama_toko", "Nama toko di bawah judul", "entry"),
            (
                "alamat",
                "Alamat (pisah '|' atau baris baru; kosong = ikut PDF)",
                "text",
            ),
            ("email", "Email (kosong = ikut PDF)", "entry"),
            ("web", "Website (kosong = ikut PDF)", "entry"),
            ("telp", "No. WA/HP (kosong = ikut PDF)", "entry"),
            ("label_telepon", "Awalan nomor WA/HP", "entry"),
        ),
    ),
    (
        "Label Data Nota",
        (
            ("label_no", "Label nomor nota", "entry"),
            ("label_tgl", "Label tanggal", "entry"),
            ("label_kasir", "Label kasir", "entry"),
            ("label_cust", "Label pelanggan", "entry"),
        ),
    ),
    (
        "Label Pembayaran",
        (
            ("label_total", "Label total", "entry"),
            ("label_bayar", "Label bayar", "entry"),
            ("label_kembali", "Label kembali", "entry"),
            ("footer_edc", "Keterangan non-tunai (EDC)", "entry"),
            ("footer_cash", "Keterangan tunai (ada kembalian)", "entry"),
        ),
    ),
    (
        "Ucapan Penutup",
        (
            ("footer_1", "Baris 1 (kosongkan bila tidak perlu)", "entry"),
            ("footer_2", "Baris 2", "entry"),
            ("footer_3", "Baris 3", "entry"),
        ),
    ),
    (
        "Kasir",
        (
            ("kasir", "Kode kasir tetap (kosong = ikut PDF)", "entry"),
            (
                "peta_kasir",
                "Padanan nama operator = kode kasir (satu per baris)",
                "peta",
            ),
        ),
    ),
    (
        "Kertas & Ukuran",
        (
            ("lebar_mm", "Lebar kertas (mm)", "number"),
            ("font_size", "Ukuran font (pt)", "number"),
        ),
    ),
)


# ---------------------------------------------------------
# UTILITAS JENDELA (Windows, tanpa dependensi tambahan)
# Dipakai untuk mendeteksi aplikasi Java yang lambat / macet / terputus.
# ---------------------------------------------------------
JUDUL_JENDELA_TERSEDIA = hasattr(ctypes, "windll")

if JUDUL_JENDELA_TERSEDIA:
    try:
        _user32 = ctypes.windll.user32
        _user32.GetWindowTextLengthW.argtypes = [ctypes.c_void_p]
        _user32.GetWindowTextW.argtypes = [
            ctypes.c_void_p, ctypes.c_wchar_p, ctypes.c_int
        ]
        _user32.IsWindowVisible.argtypes = [ctypes.c_void_p]
        _user32.GetForegroundWindow.restype = ctypes.c_void_p
        _user32.ShowWindow.argtypes = [ctypes.c_void_p, ctypes.c_int]
        _user32.SetForegroundWindow.argtypes = [ctypes.c_void_p]
    except Exception:
        pass


def judul_jendela_aktif():
    """Judul jendela yang sedang fokus; string kosong bila gagal."""
    if not JUDUL_JENDELA_TERSEDIA:
        return ""
    try:
        user32 = ctypes.windll.user32
        hwnd = user32.GetForegroundWindow()
        panjang = user32.GetWindowTextLengthW(hwnd)
        buffer = ctypes.create_unicode_buffer(panjang + 1)
        user32.GetWindowTextW(hwnd, buffer, panjang + 1)
        return buffer.value
    except Exception:
        return ""


def daftar_judul_jendela():
    """Seluruh judul jendela yang terlihat; None bila gagal dibaca."""
    if not JUDUL_JENDELA_TERSEDIA:
        return None
    judul = []
    try:
        user32 = ctypes.windll.user32
        tipe_callback = ctypes.WINFUNCTYPE(
            ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p
        )

        def kumpulkan(hwnd, _):
            if user32.IsWindowVisible(hwnd):
                panjang = user32.GetWindowTextLengthW(hwnd)
                if panjang:
                    buffer = ctypes.create_unicode_buffer(panjang + 1)
                    user32.GetWindowTextW(hwnd, buffer, panjang + 1)
                    judul.append(buffer.value)
            return True

        user32.EnumWindows(tipe_callback(kumpulkan), 0)
    except Exception:
        return None
    return judul


class _RECT(ctypes.Structure):
    _fields_ = [
        ("left", ctypes.c_long),
        ("top", ctypes.c_long),
        ("right", ctypes.c_long),
        ("bottom", ctypes.c_long),
    ]


if JUDUL_JENDELA_TERSEDIA:
    try:
        _user32.GetWindowRect.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
    except Exception:
        pass


def cari_hwnd(judul):
    """Mencari handle jendela berdasarkan judul persis."""
    if not JUDUL_JENDELA_TERSEDIA or not judul:
        return None
    hasil = {"hwnd": None}
    try:
        user32 = ctypes.windll.user32
        tipe_callback = ctypes.WINFUNCTYPE(
            ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p
        )

        def cari(hwnd, _):
            if user32.IsWindowVisible(hwnd):
                panjang = user32.GetWindowTextLengthW(hwnd)
                if panjang:
                    buffer = ctypes.create_unicode_buffer(panjang + 1)
                    user32.GetWindowTextW(hwnd, buffer, panjang + 1)
                    if buffer.value == judul:
                        hasil["hwnd"] = hwnd
                        return False
            return True

        user32.EnumWindows(tipe_callback(cari), 0)
        return hasil["hwnd"]
    except Exception:
        return None


def fokuskan_jendela(judul):
    """Membawa jendela dengan judul persis tertentu ke depan."""
    hwnd = cari_hwnd(judul)
    if not hwnd:
        return False
    try:
        user32 = ctypes.windll.user32
        user32.ShowWindow(hwnd, 9)  # SW_RESTORE
        return bool(user32.SetForegroundWindow(hwnd))
    except Exception:
        return False


def klik_judul_jendela(judul):
    """Mengaktifkan jendela dengan mengeklik title bar-nya (cadangan)."""
    hwnd = cari_hwnd(judul)
    if not hwnd:
        return False
    try:
        user32 = ctypes.windll.user32
        rect = _RECT()
        user32.GetWindowRect(hwnd, ctypes.byref(rect))
        x = (rect.left + rect.right) // 2
        y = rect.top + 12  # area title bar
        if x <= 0 or y <= 0:
            return False
        posisi_awal = pyautogui.position()
        pyautogui.click(x, y)
        pyautogui.moveTo(posisi_awal)
        return True
    except Exception:
        return False


def ambil_angka(pengaturan, kunci, bawaan, tipe=float):
    """Mengambil nilai angka dari pengaturan dengan aman."""
    try:
        return tipe(pengaturan.get(kunci, bawaan))
    except (TypeError, ValueError):
        return bawaan


def baca_entri_changelog():
    """Membaca CHANGELOG.md menjadi daftar (judul versi, isi), terbaru dulu.

    Setiap entri baru yang ditulis di CHANGELOG.md otomatis ikut tampil di
    tab Changelog tanpa perlu mengubah kode.
    """
    jalur = jalur_berkas("CHANGELOG.md")
    try:
        with open(jalur, "r", encoding="utf-8") as f:
            baris = f.read().splitlines()
    except OSError:
        return []

    entri = []
    judul = None
    isi = []

    def simpan():
        if judul is not None:
            entri.append((judul, "\n".join(isi).strip()))

    for b in baris:
        if b.startswith("## "):
            simpan()
            judul = b[3:].strip()
            isi = []
        elif judul is not None:
            isi.append(b)
    simpan()

    def kunci(item):
        cocok = re.search(r"(\d+)\.(\d+)\.(\d+)", item[0])
        if cocok:
            return tuple(int(x) for x in cocok.groups())
        return (0, 0, 0)

    entri.sort(key=kunci, reverse=True)
    return entri


def muat_kalibrasi_layar():
    """Kalibrasi pembaca layar (dari kalibrasi.json di folder aplikasi)."""
    kal = dict(pembaca_layar.KALIBRASI_BAWAAN) if pembaca_layar else {}
    jalur = jalur_berkas("kalibrasi.json")
    if os.path.exists(jalur):
        try:
            with open(jalur, "r", encoding="utf-8") as f:
                isi = json.load(f)
            if isinstance(isi, dict):
                kal.update({k: v for k, v in isi.items() if k in kal})
        except Exception:
            pass
    return kal


def muat_pengaturan():
    """Memuat pengaturan.json; membuat file bawaan bila belum ada."""
    pengaturan = dict(PENGATURAN_BAWAAN)
    if os.path.exists(NAMA_FILE_PENGATURAN):
        try:
            with open(NAMA_FILE_PENGATURAN, "r", encoding="utf-8") as f:
                isi = json.load(f)
            if isinstance(isi, dict):
                pengaturan.update(
                    {k: v for k, v in isi.items() if k in pengaturan}
                )
                # Bagian thermal digabung agar kunci baru tetap terpakai.
                if isinstance(isi.get("thermal"), dict):
                    pengaturan["thermal"] = {
                        **PENGATURAN_BAWAAN["thermal"],
                        **isi["thermal"],
                    }
        except Exception:
            pass  # file rusak -> pakai bawaan
    else:
        try:
            with open(NAMA_FILE_PENGATURAN, "w", encoding="utf-8") as f:
                json.dump(pengaturan, f, indent=2, ensure_ascii=False)
        except Exception:
            pass
    return pengaturan


class _PenulisKeLog:
    """Objek mirip file untuk menangkap keluaran skrip baris per baris.

    Setiap baris diteruskan ke UI lewat antrean agar thread pekerja tidak
    menyentuh Tkinter secara langsung.
    """

    def __init__(self, kirim):
        self._kirim = kirim
        self._sisa = ""

    def write(self, teks):
        self._sisa += teks
        while "\n" in self._sisa:
            baris, self._sisa = self._sisa.split("\n", 1)
            self._kirim(baris + "\n")
        return len(teks)

    def flush(self):
        if self._sisa:
            self._kirim(self._sisa)
            self._sisa = ""


class AutoJasperApp:
    def __init__(self, root):
        self.root = root
        self.root.title(f"Aplikasi Automasi Save PDF Jasper v{__versi__}")
        # 640 px agar lima tab (termasuk Pengaturan) tetap terbaca utuh.
        self.root.geometry("640x700")
        self.root.resizable(False, False)

        # Always On Top diatur di tab Pengaturan (disimpan di pengaturan.json)
        # dan diterapkan setelah pengaturan dimuat, di bawah.
        self.root.bind("<Unmap>", self.saat_jendela_diperkecil)
        self.root.bind("<Map>", self.saat_jendela_dipulihkan)

        # Status kontrol thread
        self.is_running = False
        # Status proses tab Bulk Print Thermal
        self._thermal_aktif = False
        # Nilai slider disimpan agar bisa dibaca thread pekerja tanpa akses Tkinter
        self._delay_multiplier = 0.6
        # Judul jendela preview terakhir (untuk verifikasi saat menutup)
        self._judul_preview = ""
        # Judul jendela aplikasi Java (agar Escape tidak dikirim ke tabel)
        self._judul_aplikasi = ""
        # Judul jendela GUI ini, agar tidak dianggap sebagai dialog target
        self._judul_gui = self.root.title()

        # Pengaturan & antrean update UI dari thread pekerja
        self.pengaturan = muat_pengaturan()
        # Always On Top: bawaan aktif, bisa dimatikan lewat tab Pengaturan.
        self._always_on_top = bool(self.pengaturan.get("always_on_top", True))
        self.root.attributes("-topmost", self._always_on_top)
        # Kecepatan respon terakhir dipakai lagi saat aplikasi dibuka ulang
        self._delay_multiplier = min(
            1.5,
            max(0.3, ambil_angka(self.pengaturan, "kecepatan_respon", 0.6)),
        )
        # Halaman aplikasi maksimal 20 baris transaksi.
        self.transaksi_per_halaman = min(
            20, max(1, ambil_angka(self.pengaturan, "transaksi_per_halaman", 20, int))
        )
        # Pembaca baris tabel (tanggal kolom ke-2, no. transaksi kolom ke-1).
        self._pembaca_layar = None
        if pembaca_layar is not None:
            try:
                self._pembaca_layar = pembaca_layar.PembacaLayar(
                    muat_kalibrasi_layar()
                )
            except Exception:
                self._pembaca_layar = None
        self._ui_queue = queue.Queue()
        self._log_lock = threading.Lock()
        self._progres_lock = threading.Lock()

        # Progres terakhir (untuk tombol Lanjutkan)
        self.progres = self.muat_progres()

        # --- TAMPILAN GUI ---
        self.create_widgets()
        self.perbarui_tombol_resume()
        self.root.after(100, self._proses_ui_queue)

        # Catat versi, lalu cek pembaruan di latar belakang (aman bila offline)
        self.log(f"Aplikasi versi {__versi__} dimulai")
        self.log(f"[INFO] Dependensi: {ringkasan_dependensi()}")
        if not OPENCV_TERSEDIA:
            self.log(
                "[PERINGATAN] OpenCV (cv2) tidak tersedia. Deteksi tombol "
                "memakai pencocokan gambar persis, sehingga tombol bisa "
                "tidak terdeteksi saat tampilan/tema berbeda."
            )
        threading.Thread(target=self._cek_pembaruan, daemon=True).start()

    def _cek_pembaruan(self):
        tag, ada_update = cek_versi_terbaru()
        if ada_update:
            self.log(
                f"Tersedia versi baru {tag}. Tutup aplikasi lalu jalankan "
                "launch.bat untuk memperbarui."
            )

    def create_widgets(self):
        # Tab: automasi Jasper (lama) dan Bulk Print Thermal (baru)
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill="both", expand=True, pady=(6, 0))
        self.tab_automasi = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_automasi, text=" Automasi Jasper ")

        # Header
        header_frame = ttk.Frame(self.tab_automasi, padding=10)
        header_frame.pack(fill="x")
        
        lbl_title = ttk.Label(
            header_frame, 
            text="Automasi Cetak Laporan PDF (Jasper)", 
            font=("Helvetica", 14, "bold")
        )
        lbl_title.pack(anchor="w")

        # Form Input Frame
        form_frame = ttk.LabelFrame(
            self.tab_automasi, text=" Pengaturan Automasi ", padding=12
        )
        form_frame.pack(fill="x", padx=15, pady=5)

        # 1. Input Tanggal Target (Toggle Calendar)
        ttk.Label(form_frame, text="Tanggal Target:").grid(row=0, column=0, sticky="w", pady=4)
        self.cal_tanggal = DateEntry(
            form_frame, 
            width=22, 
            background='#2c3e50',
            foreground='white', 
            bordercolor='#2c3e50',
            headersbackground='#34495e',
            headersforeground='white',
            date_pattern='dd-mm-yy',
            firstweekday='sunday'
        )
        self.cal_tanggal.grid(row=0, column=1, sticky="w", pady=4, padx=5)

        # 2. Input Rentang Nomor Transaksi
        ttk.Label(form_frame, text="No. Transaksi:").grid(row=1, column=0, sticky="w", pady=4)
        no_subframe = ttk.Frame(form_frame)
        no_subframe.grid(row=1, column=1, sticky="w", pady=4, padx=5)

        no_awal_tersimpan = max(
            1, ambil_angka(self.pengaturan, "no_transaksi_awal", 1, int)
        )
        no_akhir_tersimpan = max(
            no_awal_tersimpan,
            ambil_angka(self.pengaturan, "no_transaksi_akhir", 10, int),
        )

        self.ent_no_awal = ttk.Entry(no_subframe, width=10)
        self.ent_no_awal.insert(0, str(no_awal_tersimpan))
        self.ent_no_awal.pack(side="left")

        ttk.Label(no_subframe, text="sampai").pack(side="left", padx=6)

        self.ent_no_akhir = ttk.Entry(no_subframe, width=10)
        self.ent_no_akhir.insert(0, str(no_akhir_tersimpan))
        self.ent_no_akhir.pack(side="left")

        # 3. Jumlah Transaksi (otomatis dari rentang awal-akhir)
        ttk.Label(form_frame, text="Jumlah Transaksi:").grid(row=2, column=0, sticky="w", pady=4)
        self.lbl_jumlah_transaksi = ttk.Label(
            form_frame,
            text=str(no_akhir_tersimpan - no_awal_tersimpan + 1),
            font=("Helvetica", 9, "bold"),
        )
        self.lbl_jumlah_transaksi.grid(row=2, column=1, sticky="w", pady=4, padx=5)

        self.ent_no_awal.bind("<KeyRelease>", self.update_jumlah_transaksi)
        self.ent_no_akhir.bind("<KeyRelease>", self.update_jumlah_transaksi)
        # Rentang diingat saat kolom ditinggalkan atau Enter ditekan.
        for ent in (self.ent_no_awal, self.ent_no_akhir):
            ent.bind("<FocusOut>", self._simpan_rentang_transaksi)
            ent.bind("<Return>", self._simpan_rentang_transaksi)

        # 3b. Folder PDF yang diingat untuk tanggal terpilih
        ttk.Label(form_frame, text="Folder PDF:").grid(row=4, column=0, sticky="w", pady=4)
        self.lbl_folder_pdf = ttk.Label(
            form_frame, text="", font=("Helvetica", 8), wraplength=330
        )
        self.lbl_folder_pdf.grid(row=4, column=1, sticky="w", pady=4, padx=5)

        self.var_tanya_folder = tk.BooleanVar(
            value=bool(self.pengaturan.get("tanya_folder_setiap_kali", False))
        )
        self.chk_tanya_folder = ttk.Checkbutton(
            form_frame,
            text="Tanyakan folder setiap kali mulai",
            variable=self.var_tanya_folder,
            command=self._ubah_tanya_folder,
        )
        self.chk_tanya_folder.grid(row=5, column=1, sticky="w", padx=5)

        self.cal_tanggal.bind("<<DateEntrySelected>>", self.update_folder_pdf_label)
        self.update_folder_pdf_label()

        # 4. Pengaturan Kecepatan Automasi (Slider Jeda / Delay)
        ttk.Label(form_frame, text="Kecepatan Respon:").grid(row=3, column=0, sticky="w", pady=4)
        speed_subframe = ttk.Frame(form_frame)
        speed_subframe.grid(row=3, column=1, sticky="w", pady=4, padx=5)

        # Slider Nilai Multiplier Jeda (0.3x = Sangat Cepat, 1.0x = Normal)
        self.slider_speed = ttk.Scale(
            speed_subframe, 
            from_=0.3, 
            to=1.5, 
            value=self._delay_multiplier, 
            orient="horizontal", 
            length=130,
            command=self.update_label_speed
        )
        self.slider_speed.pack(side="left", padx=(0, 5))
        # Lepas geseran/panah keyboard -> simpan agar dipakai lagi nanti
        self.slider_speed.bind("<ButtonRelease-1>", self._simpan_kecepatan)
        self.slider_speed.bind("<KeyRelease>", self._simpan_kecepatan)

        self.lbl_speed_val = ttk.Label(speed_subframe, text="", font=("Helvetica", 8, "bold"))
        self.lbl_speed_val.pack(side="left")
        self.update_label_speed(self._delay_multiplier)

        # Frame Tombol Aksi
        btn_frame = ttk.Frame(self.tab_automasi, padding=10)
        btn_frame.pack(fill="x", padx=15)

        self.btn_start = tk.Button(
            btn_frame, 
            text="MULAI OTOMATISASI", 
            bg="#2ecc71", 
            fg="white", 
            font=("Helvetica", 10, "bold"),
            height=2,
            command=self.mulai_proses
        )
        self.btn_start.pack(fill="x", pady=4)

        self.btn_stop = tk.Button(
            btn_frame, 
            text="HENTIKAN PROSES", 
            bg="#e74c3c", 
            fg="white", 
            font=("Helvetica", 10, "bold"),
            height=1,
            state="disabled",
            command=self.hentikan_proses
        )
        self.btn_stop.pack(fill="x")

        self.btn_resume = tk.Button(
            btn_frame, 
            text="LANJUTKAN PROSES", 
            bg="#f39c12", 
            fg="white", 
            font=("Helvetica", 10, "bold"),
            height=1,
            state="disabled",
            command=self.lanjutkan_proses
        )
        self.btn_resume.pack(fill="x", pady=(4, 0))

        # Frame Status / Log Aktivitas
        log_frame = ttk.LabelFrame(
            self.tab_automasi, text=" Log Aktivitas ", padding=10
        )
        log_frame.pack(fill="both", expand=True, padx=15, pady=10)

        self.txt_log = tk.Text(log_frame, height=8, state="disabled", font=("Consolas", 9))
        self.txt_log.pack(fill="both", expand=True)

        # Tab kedua: konversi + cetak massal ke kertas thermal
        self.create_tab_thermal()

        # Tab input stok opname konsinyasi (dulu aplikasi di input-SO.zip)
        self.create_tab_input_konsi()

        # Tab input lewat form Input Kredit
        self.create_tab_input_kredit()

        # Tab pengaturan tampilan aplikasi
        self.create_tab_pengaturan()

        # Tab Changelog: riwayat versi aplikasi, terbaru di atas,
        # diletakkan di samping tab Pengaturan.
        self.create_tab_changelog()

        # Footer versi: nomor versi naik setiap ada pembaruan (lihat versi.py
        # dan CHANGELOG.md; `python rilis.py patch|minor|major`).
        ttk.Label(
            self.root,
            text=f"Versi {__versi__}",
            foreground="#777777",
            anchor="e",
        ).pack(fill="x", padx=12, pady=(0, 6))

    def create_tab_changelog(self):
        """Tab riwayat perubahan (membaca CHANGELOG.md, versi terbaru di atas)."""
        self.tab_changelog = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_changelog, text=" Changelog ")

        ttk.Label(
            self.tab_changelog,
            text="Riwayat Perubahan Aplikasi",
            font=("Helvetica", 13, "bold"),
            padding=(12, 10, 12, 0),
        ).pack(anchor="w")
        ttk.Label(
            self.tab_changelog,
            text="Versi terbaru tampil paling atas.",
            foreground="#777777",
            padding=(12, 0, 12, 6),
        ).pack(anchor="w")

        bingkai = ttk.Frame(self.tab_changelog, padding=(12, 0, 12, 10))
        bingkai.pack(fill="both", expand=True)

        self.txt_changelog = tk.Text(
            bingkai,
            state="normal",
            wrap="word",
            font=("Consolas", 9),
            relief="solid",
            borderwidth=1,
        )
        gulir = ttk.Scrollbar(
            bingkai, orient="vertical", command=self.txt_changelog.yview
        )
        self.txt_changelog.config(yscrollcommand=gulir.set)
        self.txt_changelog.pack(side="left", fill="both", expand=True)
        gulir.pack(side="right", fill="y")

        self.txt_changelog.tag_configure(
            "judul", font=("Consolas", 10, "bold"), foreground="#1a5276"
        )
        self.txt_changelog.tag_configure(
            "pisah", foreground="#999999"
        )

        entri = baca_entri_changelog()
        if not entri:
            self.txt_changelog.insert(
                tk.END, "CHANGELOG.md tidak ditemukan di folder aplikasi.\n"
            )
        else:
            for i, (judul, isi) in enumerate(entri):
                if i:
                    self.txt_changelog.insert(tk.END, "\n" + "-" * 60 + "\n", "pisah")
                judul_rapi = judul.replace("[", "").replace("]", "")
                self.txt_changelog.insert(tk.END, f"Versi {judul_rapi}\n", "judul")
                if isi:
                    self.txt_changelog.insert(tk.END, isi + "\n")
        self.txt_changelog.config(state="disabled")

    def create_tab_placeholder(self, judul_tab, judul_isi):
        """Membuat tab kosong sebagai penanda fitur yang belum tersedia."""
        tab = ttk.Frame(self.notebook)
        self.notebook.add(tab, text=judul_tab)
        ttk.Label(
            tab, text=judul_isi, font=("Helvetica", 12, "bold")
        ).pack(pady=(60, 6))
        ttk.Label(
            tab,
            text="Tab ini masih kosong dan akan diisi pada pembaruan berikutnya.",
            foreground="#777777",
        ).pack()

    # ------------------------------------------------------------------
    # TAB INPUT KONSI (STOK OPNAME KONSINYASI)
    # ------------------------------------------------------------------
    def create_tab_input_konsi(self):
        """Tab input konsi: jalankan otomasi isi_stok_opname.py.

        Tombol mulai terkunci sampai pengguna menyematkan file xlsx
        (sheet 'Stok Opname'). Log dan folder debug disimpan di folder yang
        sama dengan file xlsx tersebut agar progres bisa dilanjutkan.
        """
        self.tab_konsi = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_konsi, text=" Input Konsi ")

        self._konsi_aktif = False
        self._konsi_terputus = False
        self._konsi_gagal = None

        if isi_stok_opname is None:
            ttk.Label(
                self.tab_konsi,
                text=(
                    "File 'isi_stok_opname.py' tidak ditemukan.\n\n"
                    "Letakkan file itu di folder aplikasi ini."
                ),
                justify="left",
                padding=15,
            ).pack(anchor="w")
            return

        ttk.Label(
            self.tab_konsi,
            text=(
                "Sematkan file xlsx stok opname (sheet 'Stok Opname') lebih dulu. "
                "Skrip TIDAK menekan SIMPAN: periksa tabel di aplikasi Java, "
                "lalu simpan sendiri."
            ),
            wraplength=500,
            justify="left",
            padding=(12, 8, 12, 2),
        ).pack(anchor="w")

        form = ttk.LabelFrame(self.tab_konsi, text=" File XLSX (wajib) ", padding=8)
        form.pack(fill="x", padx=12, pady=6)

        self.var_konsi_xlsx = tk.StringVar()
        self.ent_konsi_xlsx = ttk.Entry(
            form, textvariable=self.var_konsi_xlsx, state="readonly"
        )
        self.ent_konsi_xlsx.pack(side="left", fill="x", expand=True)
        self.btn_konsi_pilih = ttk.Button(
            form, text="Pilih XLSX...", command=self._pilih_xlsx_konsi
        )
        self.btn_konsi_pilih.pack(side="left", padx=(6, 0))

        opsi = ttk.Frame(self.tab_konsi)
        opsi.pack(fill="x", padx=12, pady=(0, 2))
        ttk.Label(opsi, text="Kode:").pack(side="left")
        self.cmb_konsi_kode = ttk.Combobox(opsi, state="disabled", width=12)
        self.cmb_konsi_kode.pack(side="left", padx=6)
        self.cmb_konsi_kode.bind(
            "<<ComboboxSelected>>", lambda _e: self._ganti_kode_konsi()
        )

        ttk.Label(opsi, text="Uji coba baris:").pack(side="left", padx=(10, 0))
        self.ent_konsi_limit = ttk.Entry(opsi, width=6, state="disabled")
        self.ent_konsi_limit.insert(0, "0")
        self.ent_konsi_limit.pack(side="left", padx=6)

        self.btn_konsi = tk.Button(
            opsi,
            text="MULAI INPUT",
            bg="#2ecc71",
            fg="white",
            font=("Helvetica", 9, "bold"),
            state="disabled",
            command=self.mulai_input_konsi,
        )
        self.btn_konsi.pack(side="right")

        # Kolom angka yang dibaca: Total (bawaan) atau Fisik. Pilihan Fisik
        # dipakai untuk file yang kolom Total-nya kosong; tulisan hitung seperti
        # "12+3" atau "10-2=8" dihitung otomatis.
        sumber = ttk.Frame(self.tab_konsi)
        sumber.pack(fill="x", padx=12, pady=(0, 2))
        ttk.Label(sumber, text="Kolom angka:").pack(side="left")
        self.cmb_konsi_sumber = ttk.Combobox(
            sumber, state="readonly", width=7, values=("Total", "Fisik")
        )
        self.cmb_konsi_sumber.set("Total")
        self.cmb_konsi_sumber.pack(side="left", padx=6)
        self.cmb_konsi_sumber.bind(
            "<<ComboboxSelected>>", lambda _e: self._perbarui_tombol_konsi()
        )
        ttk.Label(
            sumber,
            text="Fisik: 12+3 atau 10-2=8 dihitung otomatis.",
            foreground="#777777",
        ).pack(side="left")

        # Proses ulang: log hanya catatan, bukan keputusan final. Bila tabel di
        # aplikasi Java belum disimpan/diulang, baris yang sudah OK perlu diinput
        # lagi -- centang ini agar status OK di log diabaikan.
        self.var_konsi_ulang = tk.BooleanVar(value=False)
        self.chk_konsi_ulang = ttk.Checkbutton(
            self.tab_konsi,
            text="Proses ulang semua baris (abaikan status OK di log)",
            variable=self.var_konsi_ulang,
            command=self._perbarui_tombol_konsi,
        )
        self.chk_konsi_ulang.pack(anchor="w", padx=12, pady=(2, 0))

        aksi = ttk.Frame(self.tab_konsi)
        aksi.pack(fill="x", padx=12, pady=(4, 2))

        self.btn_konsi_stop = tk.Button(
            aksi,
            text="HENTIKAN",
            bg="#e74c3c",
            fg="white",
            font=("Helvetica", 9, "bold"),
            state="disabled",
            command=self.hentikan_input_konsi,
        )
        self.btn_konsi_stop.pack(side="left")

        self.btn_konsi_lanjut = ttk.Button(
            aksi,
            text="LANJUTKAN",
            state="disabled",
            command=self.lanjutkan_input_konsi,
        )
        self.btn_konsi_lanjut.pack(side="left", padx=(6, 0))

        # Lewati: hanya untuk baris yang gagal/berhenti. Baris itu dicatat
        # LEWAT di log (tidak dicoba lagi) dan diinput manual di Java.
        self.btn_konsi_lewati = ttk.Button(
            aksi,
            text="LEWATI",
            state="disabled",
            command=self.lewati_input_konsi,
        )
        self.btn_konsi_lewati.pack(side="left", padx=(6, 0))

        self.btn_konsi_ekspor = ttk.Button(
            aksi,
            text="EKSPOR LOG ke XLSX",
            command=self.ekspor_log_konsi,
        )
        self.btn_konsi_ekspor.pack(side="right")

        self.lbl_konsi_status = ttk.Label(aksi, text="Siap.", foreground="#777777")
        self.lbl_konsi_status.pack(side="left", padx=(10, 0))

        ttk.Label(
            self.tab_konsi,
            text=(
                "Klik sel 'Kode Prod' di baris kosong pertama aplikasi Java. "
                "Hitung mundur 8 detik lalu berjalan. Darurat: gerakkan mouse "
                "ke pojok kiri-atas layar."
            ),
            wraplength=500,
            justify="left",
            foreground="#777777",
            padding=(12, 4),
        ).pack(anchor="w")

        hasil_frame = ttk.LabelFrame(self.tab_konsi, text=" Hasil ", padding=8)
        hasil_frame.pack(fill="both", expand=True, padx=12, pady=(4, 10))

        self.txt_konsi = tk.Text(
            hasil_frame, height=10, state="disabled", font=("Consolas", 8)
        )
        scroll = ttk.Scrollbar(
            hasil_frame, orient="vertical", command=self.txt_konsi.yview
        )
        self.txt_konsi.config(yscrollcommand=scroll.set)
        self.txt_konsi.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

    def _sumber_konsi(self):
        """Kolom angka yang dipilih di tab Input Konsi: 'total' atau 'fisik'."""
        pilih = self.cmb_konsi_sumber.get().strip().lower()
        return "fisik" if pilih.startswith("f") else "total"

    def _tulis_konsi(self, pesan):
        """Menambahkan teks ke kotak hasil tab Input Konsi (thread UI)."""
        self.txt_konsi.config(state="normal")
        self.txt_konsi.insert(tk.END, pesan)
        self.txt_konsi.see(tk.END)
        self.txt_konsi.config(state="disabled")

    def _pilih_xlsx_konsi(self):
        """Meminta pengguna menyematkan file xlsx, lalu membaca daftar kode."""
        path = filedialog.askopenfilename(
            title="Pilih file xlsx stok opname",
            filetypes=[("File Excel", "*.xlsx")],
        )
        if not path:
            return
        sumber = self._sumber_konsi()
        try:
            baris = isi_stok_opname.baca_excel(path, "", sumber)
        except Exception as e:
            if sumber == "total":
                messagebox.showerror(
                    "Gagal Membaca XLSX", f"File tidak bisa dibaca:\n{e}"
                )
                return
            # Kolom Fisik tidak ada/kosong: coba lagi dengan kolom Total.
            try:
                baris = isi_stok_opname.baca_excel(path, "", "total")
                sumber = "total"
            except Exception:
                messagebox.showerror(
                    "Gagal Membaca XLSX", f"File tidak bisa dibaca:\n{e}"
                )
                return

        # Semua kode kategori (digit ke-5 dan ke-6 Produk ID), ditambah
        # pilihan "Kode Lama" bila ada Produk ID 6 digit angka.
        kode = isi_stok_opname.kode_tersedia(baris)
        if not kode:
            messagebox.showerror(
                "XLSX Kosong",
                f"Tidak ada baris ber-{sumber.title()} yang bisa diinput "
                "di file ini.",
            )
            return

        self.var_konsi_xlsx.set(path)
        self.cmb_konsi_kode.config(values=kode, state="readonly")
        self.cmb_konsi_kode.set(kode[0])
        self.ent_konsi_limit.config(state="normal")
        self.btn_konsi.config(state="normal")
        self._konsi_gagal = None
        self._perbarui_tombol_konsi()
        self._tulis_konsi(
            f"File dipilih: {path}\n"
            f"{len(baris)} baris ber-{sumber.title()}; kode: {', '.join(kode)}\n"
        )

    def _ganti_kode_konsi(self):
        """Kode diganti: baris gagal dari kode sebelumnya tidak boleh dilewati."""
        self._konsi_gagal = None
        self._perbarui_tombol_konsi()

    def _log_konsi(self, kode):
        """Lokasi log konsi untuk kode terpilih (di samping file xlsx)."""
        path = self.var_konsi_xlsx.get().strip()
        if not path or isi_stok_opname is None:
            return ""
        folder = os.path.dirname(os.path.abspath(path))
        return os.path.join(
            folder, os.path.basename(isi_stok_opname.log_untuk(kode))
        )

    def _progres_konsi(self):
        """(OK, dilewati, sisa) untuk pilihan tab Input Konsi.

        None bila file/kode belum siap atau xlsx tidak bisa dibaca. Baris
        berstatus LEWAT (sengaja dilewati, akan diinput manual) tidak dihitung
        tersisa, sehingga LANJUTKAN melewatinya.
        """
        path = self.var_konsi_xlsx.get().strip()
        kode = self.cmb_konsi_kode.get().strip()
        if not path or not os.path.isfile(path) or not kode:
            return None
        try:
            semua = isi_stok_opname.baca_excel(path, kode, self._sumber_konsi())
        except Exception:
            return None
        status = isi_stok_opname.status_per_id(self._log_konsi(kode))
        sudah = sum(1 for r in semua if status.get(r["id"]) == "OK")
        lewat = sum(
            1 for r in semua if status.get(r["id"]) == isi_stok_opname.STATUS_LEWAT
        )
        return sudah, lewat, len(semua) - sudah - lewat

    def _perbarui_tombol_konsi(self):
        """Aktifkan LANJUTKAN bila masih ada baris yang belum OK di log."""
        if getattr(self, "_konsi_aktif", False):
            return
        progres = self._progres_konsi()
        if progres is None:
            self.btn_konsi_lanjut.config(state="disabled")
            self.btn_konsi_lewati.config(state="disabled")
            self.lbl_konsi_status.config(text="Siap.")
            return
        sudah, lewat, sisa = progres
        bisa = bool(sisa) and (sudah > 0 or lewat > 0 or self._konsi_terputus)
        self.btn_konsi_lanjut.config(state="normal" if bisa else "disabled")
        self.btn_konsi_lewati.config(
            state="normal" if getattr(self, "_konsi_gagal", None) else "disabled"
        )
        if bisa:
            ringkas = f"{sudah} baris sudah OK"
            if lewat:
                ringkas += f", {lewat} dilewati"
            self.lbl_konsi_status.config(
                text=f"Siap melanjutkan: {ringkas}, {sisa} tersisa."
            )
        elif not sisa:
            self.lbl_konsi_status.config(
                text="Semua baris sudah OK di log. Centang 'Proses ulang' untuk input ulang."
            )
        else:
            self.lbl_konsi_status.config(text="Siap.")

    def mulai_input_konsi(self, lanjutkan=False):
        """Menjalankan otomasi input di thread pekerja agar GUI tidak membeku.

        lanjutkan=True dipakai tombol LANJUTKAN: proses selalu meneruskan dari
        baris yang belum OK/LEWAT di log, tidak mengulang dari awal walau
        'Proses ulang semua baris' sedang dicentang.
        """
        if self._konsi_aktif:
            return
        if getattr(self, "_kredit_aktif", False):
            messagebox.showwarning(
                "Sedang Berjalan",
                "Input Kredit sedang berjalan. Selesaikan/hentikan dulu sebelum input konsi.",
            )
            return
        path = self.var_konsi_xlsx.get().strip()
        if not path or not os.path.isfile(path):
            messagebox.showwarning(
                "File XLSX", "Sematkan file xlsx terlebih dahulu."
            )
            return

        kode = self.cmb_konsi_kode.get().strip().upper()
        if not kode:
            messagebox.showwarning("Kode", "Pilih kode kategori terlebih dahulu.")
            return

        try:
            limit = max(0, int(self.ent_konsi_limit.get().strip() or "0"))
        except ValueError:
            messagebox.showwarning(
                "Uji Coba Baris", "Isi uji coba baris dengan angka (0 = semua)."
            )
            return

        self._konsi_aktif = True
        self._konsi_terputus = False
        self._konsi_gagal = None
        self._atur_tombol_konsi(True)
        ulang = False if lanjutkan else bool(self.var_konsi_ulang.get())
        sumber = self._sumber_konsi()
        self.lbl_konsi_status.config(text="Berjalan...")
        threading.Thread(
            target=self._kerjakan_input_konsi,
            args=(path, kode, limit, ulang, sumber),
            daemon=True,
        ).start()

    def _kerjakan_input_konsi(
        self, path, kode, limit, ulang=False, sumber="total"
    ):
        """Thread pekerja: jalankan isi_stok_opname.py untuk satu kode."""
        folder = os.path.dirname(os.path.abspath(path))
        penulis = _PenulisKeLog(
            lambda teks: self._ui_queue.put(
                lambda t=teks: self._tulis_konsi(t)
            )
        )
        folder_lama = isi_stok_opname.FOLDER_KERJA
        isi_stok_opname.FOLDER_KERJA = folder
        isi_stok_opname.DIMINTA_BERHENTI = False
        selesai_semua = False
        sedang = None
        log_file = None
        try:
            with contextlib.redirect_stdout(penulis):
                isi_stok_opname.pisahkan_log_lama()
                log_file = isi_stok_opname.log_untuk(kode)
                semua = isi_stok_opname.baca_excel(path, kode, sumber)
                selesai = isi_stok_opname.sudah_selesai(log_file)
                sudah = len(selesai & {r["id"] for r in semua})
                todo = (
                    list(semua)
                    if ulang
                    else [r for r in semua if r["id"] not in selesai]
                )
                if limit:
                    todo = todo[:limit]

                print(f"Versi aplikasi {__versi__}")
                print(
                    f"Kode {kode}: {len(semua)} baris punya {sumber.title()}, "
                    f"{sudah} sudah OK di log, {len(todo)} akan diproses "
                    + ("(proses ulang: status OK diabaikan)." if ulang else ".")
                )
                print(f"Log kode ini: {log_file}")
                if not todo:
                    if semua:
                        print(
                            "Tidak ada baris yang perlu diproses: semua baris "
                            "sudah OK di log. Centang 'Proses ulang semua baris' "
                            "lalu tekan MULAI INPUT lagi bila ingin input ulang."
                        )
                    else:
                        print(
                            f"Tidak ada baris ber-{sumber.title()} untuk "
                            f"kode {kode}."
                        )
                    return

                isi_stok_opname.init_gui(None)
                print(
                    "Klik sel 'Kode Prod' di BARIS KOSONG pertama pada "
                    "aplikasi Java. Mouse ke pojok kiri-atas = berhenti."
                )
                for s in range(isi_stok_opname.COUNTDOWN_DETIK, 0, -1):
                    isi_stok_opname.cek_berhenti()
                    print(f"Mulai dalam {s} detik...")
                    time.sleep(1)

                args = SimpleNamespace(
                    verifikasi_tabel=False, no_cek_fisik=False
                )
                for i, rec in enumerate(todo, 1):
                    print(f"[{i}/{len(todo)}] {rec['id']}  {rec['nama']}  -> {rec['total']}")
                    sedang = rec
                    isi_stok_opname.proses(rec, i, args, log_file)
                    sedang = None
                selesai_semua = True
                print("\nSelesai. Periksa tabel, lalu tekan SIMPAN secara manual.")
        except SystemExit as e:
            penulis.write(f"\n[GAGAL] Persiapan berhenti (kode {e.code}).\n")
        except Exception as e:
            if type(e).__name__ == "FailSafeException":
                penulis.write(
                    "\nDihentikan lewat fail-safe (mouse di pojok kiri-atas layar).\n"
                )
            elif type(e).__name__ == "Berhenti":
                penulis.write(f"\n[BERHENTI] {e}\n")
            else:
                penulis.write(f"\n[GAGAL] {type(e).__name__}: {e}\n")
        finally:
            gagal = None
            if sedang is not None and log_file:
                try:
                    if (isi_stok_opname.status_per_id(log_file).get(sedang["id"])
                            == "PERLU DICEK"):
                        gagal = sedang
                except Exception:
                    pass
            isi_stok_opname.FOLDER_KERJA = folder_lama
            penulis.flush()
            self._ui_queue.put(
                lambda ok=selesai_semua, g=gagal: self._selesai_input_konsi(ok, g)
            )

    def _atur_tombol_konsi(self, aktif):
        """Mengatur tombol tab Input Konsi saat berjalan/selesai."""
        kondisi = "disabled" if aktif else "normal"
        self.btn_konsi.config(
            state=kondisi, text="BERJALAN..." if aktif else "MULAI INPUT"
        )
        self.btn_konsi_pilih.config(state=kondisi)
        self.cmb_konsi_kode.config(state="disabled" if aktif else "readonly")
        self.cmb_konsi_sumber.config(state="disabled" if aktif else "readonly")
        self.ent_konsi_limit.config(state=kondisi)
        self.chk_konsi_ulang.config(state=kondisi)
        self.btn_konsi_stop.config(state="normal" if aktif else "disabled")
        if aktif:
            self.btn_konsi_lanjut.config(state="disabled")
            self.btn_konsi_lewati.config(state="disabled")
        else:
            self._perbarui_tombol_konsi()

    def hentikan_input_konsi(self):
        """Meminta otomasi konsi berhenti pada langkah aman berikutnya."""
        if not self._konsi_aktif or isi_stok_opname is None:
            return
        isi_stok_opname.DIMINTA_BERHENTI = True
        self.btn_konsi_stop.config(state="disabled")
        self.lbl_konsi_status.config(
            text="Berhenti setelah langkah aman berikutnya..."
        )
        self._tulis_konsi(
            "\n[STOP] Diminta berhenti. Proses berhenti pada langkah aman "
            "berikutnya; baris yang sudah OK tetap tercatat di log.\n"
        )

    def lewati_input_konsi(self):
        """Tandai baris yang gagal sebagai LEWAT agar tidak dicoba lagi.

        Baris itu akan diinput manual oleh pengguna di aplikasi Java; setelah
        itu LANJUTKAN melanjutkan ke baris berikutnya.
        """
        if self._konsi_aktif or isi_stok_opname is None:
            return
        rec = getattr(self, "_konsi_gagal", None)
        if not rec:
            return
        kode = self.cmb_konsi_kode.get().strip().upper()
        log_file = self._log_konsi(kode)
        if not log_file:
            return
        isi_stok_opname.tulis_log(
            [
                datetime.now().isoformat(timespec="seconds"),
                rec["id"],
                rec["nama"],
                rec["total"],
                isi_stok_opname.STATUS_LEWAT,
                "dilewati; akan diinput manual",
            ],
            log_file,
        )
        self._tulis_konsi(
            f"\n[LEWATI] {rec['id']} - {rec['nama']} ditandai dilewati "
            "(input manual). LANJUTKAN untuk baris berikutnya.\n"
        )
        self._konsi_gagal = None
        self._konsi_terputus = True
        self._perbarui_tombol_konsi()

    def lanjutkan_input_konsi(self):
        """Resume input konsi dari proses terakhir yang berhenti/dihentikan.

        Baris yang sudah berstatus OK di log dilewati, jadi proses lanjut di
        baris pertama yang belum selesai (dipakai setelah HENTIKAN, gagal,
        fail-safe, atau aplikasi ditutup di tengah proses).
        """
        if self._konsi_aktif:
            return
        progres = self._progres_konsi()
        if progres is None:
            messagebox.showwarning(
                "Lanjutkan",
                "Sematkan file xlsx dan pilih kode terlebih dahulu.",
            )
            return
        sudah, lewat, sisa = progres
        if not sisa:
            messagebox.showinfo(
                "Lanjutkan",
                "Semua baris untuk kode ini sudah OK/dilewati di log.\n\n"
                "Centang 'Proses ulang semua baris' bila ingin menginput ulang.",
            )
            return
        self._konsi_terputus = False
        self._konsi_gagal = None
        ringkas = f"{sudah} baris sudah OK"
        if lewat:
            ringkas += f", {lewat} dilewati (input manual)"
        self._tulis_konsi(
            f"\n[LANJUT] Melanjutkan {sisa} baris yang belum selesai "
            f"({ringkas}).\n"
        )
        self.mulai_input_konsi(lanjutkan=True)

    def ekspor_log_konsi(self):
        """Ekspor log konsi kode terpilih menjadi xlsx (folder log-xlsx)."""
        self._ekspor_log(
            modul=isi_stok_opname,
            path=self.var_konsi_xlsx.get().strip(),
            kode=self.cmb_konsi_kode.get().strip().upper(),
            tulis=self._tulis_konsi,
            label=self.lbl_konsi_status,
        )

    def _ekspor_log(self, modul, path, kode, tulis, label):
        """Tugas bersama tombol EKSPOR LOG (konsi & kredit)."""
        if log_x_xlsx is None or modul is None:
            messagebox.showerror(
                "Ekspor Log", "File 'log_x_xlsx.py' tidak ditemukan."
            )
            return
        if not path or not os.path.isfile(path):
            messagebox.showwarning(
                "Ekspor Log", "Sematkan file xlsx terlebih dahulu."
            )
            return
        if not kode:
            messagebox.showwarning(
                "Ekspor Log", "Pilih kode kategori terlebih dahulu."
            )
            return

        folder = os.path.dirname(os.path.abspath(path))
        log_file = os.path.join(folder, os.path.basename(modul.log_untuk(kode)))
        if not os.path.isfile(log_file):
            tulis(f"Belum ada log untuk kode {kode}: {log_file}\n")
            messagebox.showinfo(
                "Ekspor Log",
                f"Belum ada log untuk kode {kode}.\n\n{log_file}\n\n"
                "Jalankan input dulu, lalu ekspor lagi.",
            )
            return
        try:
            tujuan = log_x_xlsx.ekspor(log_file)
        except Exception as e:
            messagebox.showerror(
                "Gagal Ekspor Log", f"{type(e).__name__}: {e}"
            )
            return
        tulis(f"Log kode {kode} diekspor ke XLSX: {tujuan}\n")
        label.config(text="Log diekspor ke XLSX.")
        messagebox.showinfo("Ekspor Log", f"File dibuat:\n{tujuan}")

    def _selesai_input_konsi(self, selesai_semua=True, gagal=None):
        self._konsi_aktif = False
        self._konsi_terputus = not selesai_semua
        self._konsi_gagal = gagal
        self._atur_tombol_konsi(False)
        if selesai_semua:
            self.lbl_konsi_status.config(
                text="Selesai. Periksa tabel lalu SIMPAN manual."
            )
            return
        if gagal is not None:
            self.lbl_konsi_status.config(
                text=(
                    f"Terhenti di {gagal['id']}. LEWATI untuk input manual, "
                    "atau LANJUTKAN untuk mencoba lagi."
                )
            )
            return
        progres = self._progres_konsi()
        sisa = progres[2] if progres else 0
        self.lbl_konsi_status.config(
            text=(
                f"Terhenti: {sisa} baris belum diproses. LANJUTKAN untuk "
                "meneruskan (baris OK dilewati)."
                if sisa
                else "Terhenti. LANJUTKAN untuk meneruskan (baris OK dilewati)."
            )
        )

    # ------------------------------------------------------------------
    # TAB INPUT KREDIT
    # ------------------------------------------------------------------
    # Duplikat tab Input Konsi, tetapi memakai isi_input_kredit.py: alur input
    # produknya beda dan log progresnya terpisah (log-hasil-kredit-<KODE>.csv).
    def create_tab_input_kredit(self):
        """Tab input kredit: jalankan otomasi isi_input_kredit.py."""
        self.tab_kredit = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_kredit, text=" Input Kredit ")

        self._kredit_aktif = False
        self._kredit_terputus = False
        self._kredit_gagal = None

        if isi_input_kredit is None:
            ttk.Label(
                self.tab_kredit,
                text=(
                    "File 'isi_input_kredit.py' tidak ditemukan.\n\n"
                    "Letakkan file itu di folder aplikasi ini."
                ),
                justify="left",
                padding=15,
            ).pack(anchor="w")
            return

        ttk.Label(
            self.tab_kredit,
            text=(
                "Sematkan file xlsx lebih dulu (sheet 'Input Kredit'; bila tidak ada "
                "dipakai sheet 'Stok Opname'). Log progres disimpan terpisah dari "
                "Input Konsi. Skrip TIDAK menekan SIMPAN."
            ),
            wraplength=500,
            justify="left",
            padding=(12, 8, 12, 2),
        ).pack(anchor="w")

        form = ttk.LabelFrame(self.tab_kredit, text=" File XLSX (wajib) ", padding=8)
        form.pack(fill="x", padx=12, pady=6)

        self.var_kredit_xlsx = tk.StringVar()
        self.ent_kredit_xlsx = ttk.Entry(
            form, textvariable=self.var_kredit_xlsx, state="readonly"
        )
        self.ent_kredit_xlsx.pack(side="left", fill="x", expand=True)
        self.btn_kredit_pilih = ttk.Button(
            form, text="Pilih XLSX...", command=self._pilih_xlsx_kredit
        )
        self.btn_kredit_pilih.pack(side="left", padx=(6, 0))

        opsi = ttk.Frame(self.tab_kredit)
        opsi.pack(fill="x", padx=12, pady=(0, 2))
        ttk.Label(opsi, text="Kode:").pack(side="left")
        self.cmb_kredit_kode = ttk.Combobox(opsi, state="disabled", width=12)
        self.cmb_kredit_kode.pack(side="left", padx=6)
        self.cmb_kredit_kode.bind(
            "<<ComboboxSelected>>", lambda _e: self._ganti_kode_kredit()
        )

        ttk.Label(opsi, text="Uji coba baris:").pack(side="left", padx=(10, 0))
        self.ent_kredit_limit = ttk.Entry(opsi, width=6, state="disabled")
        self.ent_kredit_limit.insert(0, "0")
        self.ent_kredit_limit.pack(side="left", padx=6)

        self.btn_kredit = tk.Button(
            opsi,
            text="MULAI INPUT",
            bg="#2ecc71",
            fg="white",
            font=("Helvetica", 9, "bold"),
            state="disabled",
            command=self.mulai_input_kredit,
        )
        self.btn_kredit.pack(side="right")

        # Kolom angka: Total (bawaan) atau Fisik (dihitung bila berisi tulisan
        # hitung seperti "12+3"). Lihat tab Input Konsi.
        sumber = ttk.Frame(self.tab_kredit)
        sumber.pack(fill="x", padx=12, pady=(0, 2))
        ttk.Label(sumber, text="Kolom angka:").pack(side="left")
        self.cmb_kredit_sumber = ttk.Combobox(
            sumber, state="readonly", width=7, values=("Total", "Fisik")
        )
        self.cmb_kredit_sumber.set("Total")
        self.cmb_kredit_sumber.pack(side="left", padx=6)
        self.cmb_kredit_sumber.bind(
            "<<ComboboxSelected>>", lambda _e: self._perbarui_tombol_kredit()
        )
        ttk.Label(
            sumber,
            text="Fisik: 12+3 atau 10-2=8 dihitung otomatis.",
            foreground="#777777",
        ).pack(side="left")

        # Proses ulang: abaikan status OK di log kredit (lihat tab Input Konsi).
        self.var_kredit_ulang = tk.BooleanVar(value=False)
        self.chk_kredit_ulang = ttk.Checkbutton(
            self.tab_kredit,
            text="Proses ulang semua baris (abaikan status OK di log)",
            variable=self.var_kredit_ulang,
            command=self._perbarui_tombol_kredit,
        )
        self.chk_kredit_ulang.pack(anchor="w", padx=12, pady=(2, 0))

        aksi = ttk.Frame(self.tab_kredit)
        aksi.pack(fill="x", padx=12, pady=(4, 2))

        self.btn_kredit_stop = tk.Button(
            aksi,
            text="HENTIKAN",
            bg="#e74c3c",
            fg="white",
            font=("Helvetica", 9, "bold"),
            state="disabled",
            command=self.hentikan_input_kredit,
        )
        self.btn_kredit_stop.pack(side="left")

        self.btn_kredit_lanjut = ttk.Button(
            aksi,
            text="LANJUTKAN",
            state="disabled",
            command=self.lanjutkan_input_kredit,
        )
        self.btn_kredit_lanjut.pack(side="left", padx=(6, 0))

        # Lewati: hanya untuk baris yang gagal/berhenti. Baris itu dicatat
        # LEWAT di log (tidak dicoba lagi) dan diinput manual di Java.
        self.btn_kredit_lewati = ttk.Button(
            aksi,
            text="LEWATI",
            state="disabled",
            command=self.lewati_input_kredit,
        )
        self.btn_kredit_lewati.pack(side="left", padx=(6, 0))

        self.btn_kredit_ekspor = ttk.Button(
            aksi,
            text="EKSPOR LOG ke XLSX",
            command=self.ekspor_log_kredit,
        )
        self.btn_kredit_ekspor.pack(side="right")

        self.lbl_kredit_status = ttk.Label(aksi, text="Siap.", foreground="#777777")
        self.lbl_kredit_status.pack(side="left", padx=(10, 0))

        ttk.Label(
            self.tab_kredit,
            text=(
                "Klik sel 'Kode Prod' di baris kosong pertama jendela STOK "
                "OPNAME (form input kredit) pada aplikasi Java. Hitung mundur "
                "8 detik lalu berjalan. Darurat: gerakkan mouse ke pojok "
                "kiri-atas layar."
            ),
            wraplength=500,
            justify="left",
            foreground="#777777",
            padding=(12, 4),
        ).pack(anchor="w")

        hasil_frame = ttk.LabelFrame(self.tab_kredit, text=" Hasil ", padding=8)
        hasil_frame.pack(fill="both", expand=True, padx=12, pady=(4, 10))

        self.txt_kredit = tk.Text(
            hasil_frame, height=10, state="disabled", font=("Consolas", 8)
        )
        scroll = ttk.Scrollbar(
            hasil_frame, orient="vertical", command=self.txt_kredit.yview
        )
        self.txt_kredit.config(yscrollcommand=scroll.set)
        self.txt_kredit.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

    def _sumber_kredit(self):
        """Kolom angka yang dipilih di tab Input Kredit: 'total' atau 'fisik'."""
        pilih = self.cmb_kredit_sumber.get().strip().lower()
        return "fisik" if pilih.startswith("f") else "total"

    def _tulis_kredit(self, pesan):
        """Menambahkan teks ke kotak hasil tab Input Kredit (thread UI)."""
        self.txt_kredit.config(state="normal")
        self.txt_kredit.insert(tk.END, pesan)
        self.txt_kredit.see(tk.END)
        self.txt_kredit.config(state="disabled")

    def _pilih_xlsx_kredit(self):
        """Meminta pengguna menyematkan file xlsx, lalu membaca daftar kode."""
        path = filedialog.askopenfilename(
            title="Pilih file xlsx untuk input kredit",
            filetypes=[("File Excel", "*.xlsx")],
        )
        if not path:
            return
        sumber = self._sumber_kredit()
        try:
            baris = isi_input_kredit.baca_excel(path, "", sumber)
        except Exception as e:
            if sumber == "total":
                messagebox.showerror(
                    "Gagal Membaca XLSX", f"File tidak bisa dibaca:\n{e}"
                )
                return
            # Kolom Fisik tidak ada/kosong: coba lagi dengan kolom Total.
            try:
                baris = isi_input_kredit.baca_excel(path, "", "total")
                sumber = "total"
            except Exception:
                messagebox.showerror(
                    "Gagal Membaca XLSX", f"File tidak bisa dibaca:\n{e}"
                )
                return

        kode = sorted(
            {
                r["id"][4:6].upper()
                for r in baris
                if len(r["id"]) >= 6 and r["id"][4:6].strip()
            }
        )
        if not kode:
            messagebox.showerror(
                "XLSX Kosong",
                f"Tidak ada baris ber-{sumber.title()} yang bisa diinput "
                "di file ini.",
            )
            return

        self.var_kredit_xlsx.set(path)
        self.cmb_kredit_kode.config(values=kode, state="readonly")
        self.cmb_kredit_kode.set(kode[0])
        self.ent_kredit_limit.config(state="normal")
        self.btn_kredit.config(state="normal")
        self._kredit_gagal = None
        self._perbarui_tombol_kredit()
        self._tulis_kredit(
            f"File dipilih: {path}\n"
            f"{len(baris)} baris ber-{sumber.title()}; kode: {', '.join(kode)}\n"
        )

    def _ganti_kode_kredit(self):
        """Kode diganti: baris gagal dari kode sebelumnya tidak boleh dilewati."""
        self._kredit_gagal = None
        self._perbarui_tombol_kredit()

    def _log_kredit(self, kode):
        """Lokasi log kredit untuk kode terpilih (di samping file xlsx)."""
        path = self.var_kredit_xlsx.get().strip()
        if not path or isi_input_kredit is None:
            return ""
        folder = os.path.dirname(os.path.abspath(path))
        return os.path.join(
            folder, os.path.basename(isi_input_kredit.log_untuk(kode))
        )

    def _progres_kredit(self):
        """(OK, dilewati, sisa) untuk pilihan tab Input Kredit.

        Baris berstatus LEWAT (sengaja dilewati, akan diinput manual) tidak
        dihitung tersisa, sehingga LANJUTKAN melewatinya.
        """
        path = self.var_kredit_xlsx.get().strip()
        kode = self.cmb_kredit_kode.get().strip()
        if not path or not os.path.isfile(path) or not kode:
            return None
        try:
            semua = isi_input_kredit.baca_excel(path, kode, self._sumber_kredit())
        except Exception:
            return None
        status = isi_input_kredit.status_per_id(self._log_kredit(kode))
        sudah = sum(1 for r in semua if status.get(r["id"]) == "OK")
        lewat = sum(
            1 for r in semua if status.get(r["id"]) == isi_input_kredit.STATUS_LEWAT
        )
        return sudah, lewat, len(semua) - sudah - lewat

    def _perbarui_tombol_kredit(self):
        """Aktifkan LANJUTKAN bila masih ada baris yang belum OK di log."""
        if getattr(self, "_kredit_aktif", False):
            return
        progres = self._progres_kredit()
        if progres is None:
            self.btn_kredit_lanjut.config(state="disabled")
            self.btn_kredit_lewati.config(state="disabled")
            self.lbl_kredit_status.config(text="Siap.")
            return
        sudah, lewat, sisa = progres
        bisa = bool(sisa) and (sudah > 0 or lewat > 0 or self._kredit_terputus)
        self.btn_kredit_lanjut.config(state="normal" if bisa else "disabled")
        self.btn_kredit_lewati.config(
            state="normal" if getattr(self, "_kredit_gagal", None) else "disabled"
        )
        if bisa:
            ringkas = f"{sudah} baris sudah OK"
            if lewat:
                ringkas += f", {lewat} dilewati"
            self.lbl_kredit_status.config(
                text=f"Siap melanjutkan: {ringkas}, {sisa} tersisa."
            )
        elif not sisa:
            self.lbl_kredit_status.config(
                text="Semua baris sudah OK di log. Centang 'Proses ulang' untuk input ulang."
            )
        else:
            self.lbl_kredit_status.config(text="Siap.")

    def mulai_input_kredit(self, lanjutkan=False):
        """Menjalankan otomasi input kredit di thread pekerja.

        lanjutkan=True dipakai tombol LANJUTKAN: proses selalu meneruskan dari
        baris yang belum OK/LEWAT di log, tidak mengulang dari awal walau
        'Proses ulang semua baris' sedang dicentang.
        """
        if self._kredit_aktif:
            return
        if getattr(self, "_konsi_aktif", False):
            messagebox.showwarning(
                "Sedang Berjalan",
                "Input Konsi sedang berjalan. Selesaikan/hentikan dulu sebelum input kredit.",
            )
            return
        path = self.var_kredit_xlsx.get().strip()
        if not path or not os.path.isfile(path):
            messagebox.showwarning(
                "File XLSX", "Sematkan file xlsx terlebih dahulu."
            )
            return

        kode = self.cmb_kredit_kode.get().strip().upper()
        if not kode:
            messagebox.showwarning("Kode", "Pilih kode kategori terlebih dahulu.")
            return

        try:
            limit = max(0, int(self.ent_kredit_limit.get().strip() or "0"))
        except ValueError:
            messagebox.showwarning(
                "Uji Coba Baris", "Isi uji coba baris dengan angka (0 = semua)."
            )
            return

        self._kredit_aktif = True
        self._kredit_terputus = False
        self._kredit_gagal = None
        self._atur_tombol_kredit(True)
        ulang = False if lanjutkan else bool(self.var_kredit_ulang.get())
        sumber = self._sumber_kredit()
        self.lbl_kredit_status.config(text="Berjalan...")
        threading.Thread(
            target=self._kerjakan_input_kredit,
            args=(path, kode, limit, ulang, sumber),
            daemon=True,
        ).start()

    def _kerjakan_input_kredit(
        self, path, kode, limit, ulang=False, sumber="total"
    ):
        """Thread pekerja: jalankan isi_input_kredit.py untuk satu kode."""
        folder = os.path.dirname(os.path.abspath(path))
        penulis = _PenulisKeLog(
            lambda teks: self._ui_queue.put(
                lambda t=teks: self._tulis_kredit(t)
            )
        )
        folder_lama = isi_input_kredit.FOLDER_KERJA
        isi_input_kredit.FOLDER_KERJA = folder
        isi_input_kredit.DIMINTA_BERHENTI = False
        selesai_semua = False
        sedang = None
        log_file = None
        try:
            with contextlib.redirect_stdout(penulis):
                log_file = isi_input_kredit.log_untuk(kode)
                semua = isi_input_kredit.baca_excel(path, kode, sumber)
                selesai = isi_input_kredit.sudah_selesai(log_file)
                sudah = len(selesai & {r["id"] for r in semua})
                todo = (
                    list(semua)
                    if ulang
                    else [r for r in semua if r["id"] not in selesai]
                )
                if limit:
                    todo = todo[:limit]

                print(f"Versi aplikasi {__versi__}")
                print(
                    f"Kode {kode}: {len(semua)} baris punya {sumber.title()}, "
                    f"{sudah} sudah OK di log kredit, {len(todo)} akan diproses "
                    + ("(proses ulang: status OK diabaikan)." if ulang else ".")
                )
                print(f"Log kredit kode ini: {log_file}")
                if not todo:
                    if semua:
                        print(
                            "Tidak ada baris yang perlu diproses: semua baris "
                            "sudah OK di log. Centang 'Proses ulang semua baris' "
                            "lalu tekan MULAI INPUT KREDIT lagi bila ingin input "
                            "ulang."
                        )
                    else:
                        print(
                            f"Tidak ada baris ber-{sumber.title()} untuk "
                            f"kode {kode}."
                        )
                    return

                isi_input_kredit.init_gui(None)
                print(
                    "Klik sel 'Kode Prod' di BARIS KOSONG pertama jendela STOK "
                    "OPNAME. Mouse ke pojok kiri-atas = berhenti."
                )
                for s in range(isi_input_kredit.COUNTDOWN_DETIK, 0, -1):
                    isi_input_kredit.cek_berhenti()
                    print(f"Mulai dalam {s} detik...")
                    time.sleep(1)

                args = SimpleNamespace(
                    verifikasi_tabel=False, no_cek_fisik=False
                )
                for i, rec in enumerate(todo, 1):
                    print(f"[{i}/{len(todo)}] {rec['id']}  {rec['nama']}  -> {rec['total']}")
                    sedang = rec
                    isi_input_kredit.proses(rec, i, args, log_file)
                    sedang = None
                selesai_semua = True
                print("\nSelesai. Periksa tabel, lalu tekan SIMPAN secara manual.")
        except SystemExit as e:
            penulis.write(f"\n[GAGAL] Persiapan berhenti (kode {e.code}).\n")
        except Exception as e:
            if type(e).__name__ == "FailSafeException":
                penulis.write(
                    "\nDihentikan lewat fail-safe (mouse di pojok kiri-atas layar).\n"
                )
            elif type(e).__name__ == "Berhenti":
                penulis.write(f"\n[BERHENTI] {e}\n")
            else:
                penulis.write(f"\n[GAGAL] {type(e).__name__}: {e}\n")
        finally:
            gagal = None
            if sedang is not None and log_file:
                try:
                    if (isi_input_kredit.status_per_id(log_file).get(sedang["id"])
                            == "PERLU DICEK"):
                        gagal = sedang
                except Exception:
                    pass
            isi_input_kredit.FOLDER_KERJA = folder_lama
            penulis.flush()
            self._ui_queue.put(
                lambda ok=selesai_semua, g=gagal: self._selesai_input_kredit(ok, g)
            )

    def _atur_tombol_kredit(self, aktif):
        """Mengatur tombol tab Input Kredit saat berjalan/selesai."""
        kondisi = "disabled" if aktif else "normal"
        self.btn_kredit.config(
            state=kondisi, text="BERJALAN..." if aktif else "MULAI INPUT"
        )
        self.btn_kredit_pilih.config(state=kondisi)
        self.cmb_kredit_kode.config(state="disabled" if aktif else "readonly")
        self.cmb_kredit_sumber.config(state="disabled" if aktif else "readonly")
        self.ent_kredit_limit.config(state=kondisi)
        self.chk_kredit_ulang.config(state=kondisi)
        self.btn_kredit_stop.config(state="normal" if aktif else "disabled")
        if aktif:
            self.btn_kredit_lanjut.config(state="disabled")
            self.btn_kredit_lewati.config(state="disabled")
        else:
            self._perbarui_tombol_kredit()

    def hentikan_input_kredit(self):
        """Meminta otomasi kredit berhenti pada langkah aman berikutnya."""
        if not self._kredit_aktif or isi_input_kredit is None:
            return
        isi_input_kredit.DIMINTA_BERHENTI = True
        self.btn_kredit_stop.config(state="disabled")
        self.lbl_kredit_status.config(
            text="Berhenti setelah langkah aman berikutnya..."
        )
        self._tulis_kredit(
            "\n[STOP] Diminta berhenti. Proses berhenti pada langkah aman "
            "berikutnya; baris yang sudah OK tetap tercatat di log.\n"
        )

    def lewati_input_kredit(self):
        """Tandai baris kredit yang gagal sebagai LEWAT agar tidak dicoba lagi."""
        if self._kredit_aktif or isi_input_kredit is None:
            return
        rec = getattr(self, "_kredit_gagal", None)
        if not rec:
            return
        kode = self.cmb_kredit_kode.get().strip().upper()
        log_file = self._log_kredit(kode)
        if not log_file:
            return
        isi_input_kredit.tulis_log(
            [
                datetime.now().isoformat(timespec="seconds"),
                rec["id"],
                rec["nama"],
                rec["total"],
                isi_input_kredit.STATUS_LEWAT,
                "dilewati; akan diinput manual",
            ],
            log_file,
        )
        self._tulis_kredit(
            f"\n[LEWATI] {rec['id']} - {rec['nama']} ditandai dilewati "
            "(input manual). LANJUTKAN untuk baris berikutnya.\n"
        )
        self._kredit_gagal = None
        self._kredit_terputus = True
        self._perbarui_tombol_kredit()

    def lanjutkan_input_kredit(self):
        """Resume input kredit dari proses terakhir yang berhenti/dihentikan.

        Baris yang sudah OK di log dilewati, jadi proses lanjut di baris
        pertama yang belum selesai.
        """
        if self._kredit_aktif:
            return
        progres = self._progres_kredit()
        if progres is None:
            messagebox.showwarning(
                "Lanjutkan",
                "Sematkan file xlsx dan pilih kode terlebih dahulu.",
            )
            return
        sudah, lewat, sisa = progres
        if not sisa:
            messagebox.showinfo(
                "Lanjutkan",
                "Semua baris untuk kode ini sudah OK/dilewati di log.\n\n"
                "Centang 'Proses ulang semua baris' bila ingin menginput ulang.",
            )
            return
        self._kredit_terputus = False
        self._kredit_gagal = None
        ringkas = f"{sudah} baris sudah OK"
        if lewat:
            ringkas += f", {lewat} dilewati (input manual)"
        self._tulis_kredit(
            f"\n[LANJUT] Melanjutkan {sisa} baris yang belum selesai "
            f"({ringkas}).\n"
        )
        self.mulai_input_kredit(lanjutkan=True)

    def ekspor_log_kredit(self):
        """Ekspor log kredit kode terpilih menjadi xlsx (folder log-xlsx)."""
        self._ekspor_log(
            modul=isi_input_kredit,
            path=self.var_kredit_xlsx.get().strip(),
            kode=self.cmb_kredit_kode.get().strip().upper(),
            tulis=self._tulis_kredit,
            label=self.lbl_kredit_status,
        )

    def _selesai_input_kredit(self, selesai_semua=True, gagal=None):
        self._kredit_aktif = False
        self._kredit_terputus = not selesai_semua
        self._kredit_gagal = gagal
        self._atur_tombol_kredit(False)
        if selesai_semua:
            self.lbl_kredit_status.config(
                text="Selesai. Periksa tabel lalu SIMPAN manual."
            )
            return
        if gagal is not None:
            self.lbl_kredit_status.config(
                text=(
                    f"Terhenti di {gagal['id']}. LEWATI untuk input manual, "
                    "atau LANJUTKAN untuk mencoba lagi."
                )
            )
            return
        progres = self._progres_kredit()
        sisa = progres[2] if progres else 0
        self.lbl_kredit_status.config(
            text=(
                f"Terhenti: {sisa} baris belum diproses. LANJUTKAN untuk "
                "meneruskan (baris OK dilewati)."
                if sisa
                else "Terhenti. LANJUTKAN untuk meneruskan (baris OK dilewati)."
            )
        )

    # ------------------------------------------------------------------
    # TAB BULK PRINT THERMAL
    # ------------------------------------------------------------------
    def create_tab_thermal(self):
        """Membuat tab konversi nota A4 menjadi PDF kertas thermal."""
        self.tab_thermal = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_thermal, text=" Bulk Print Dokumen ")

        if konversi_thermal is None:
            ttk.Label(
                self.tab_thermal,
                text=(
                    "Fitur ini butuh library 'pymupdf'.\n\n"
                    "Jalankan di CMD:\npip install pymupdf"
                ),
                justify="left",
                padding=15,
            ).pack(anchor="w")
            return

        pengaturan_thermal = self.pengaturan.get("thermal", {})

        ttk.Label(
            self.tab_thermal,
            text=(
                "PDF nota A4 diubah ke format kertas thermal lebih dulu, "
                "lalu dicetak berurutan."
            ),
            wraplength=500,
            justify="left",
            padding=(12, 8, 12, 2),
        ).pack(anchor="w")

        # Daftar PDF yang akan diproses
        list_frame = ttk.LabelFrame(self.tab_thermal, text=" Daftar PDF ", padding=8)
        list_frame.pack(fill="both", expand=True, padx=12, pady=6)

        self.lst_pdf = tk.Listbox(
            list_frame, height=5, selectmode="extended", font=("Consolas", 8)
        )
        scroll = ttk.Scrollbar(
            list_frame, orient="vertical", command=self.lst_pdf.yview
        )
        self.lst_pdf.config(yscrollcommand=scroll.set)
        self.lst_pdf.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

        baris_tombol = ttk.Frame(self.tab_thermal)
        baris_tombol.pack(fill="x", padx=12)
        ttk.Button(
            baris_tombol, text="Tambah File...", command=self.tambah_file_thermal
        ).pack(side="left")
        ttk.Button(
            baris_tombol, text="Tambah Folder...", command=self.tambah_folder_thermal
        ).pack(side="left", padx=6)
        ttk.Button(
            baris_tombol, text="Hapus Terpilih", command=self.hapus_file_thermal
        ).pack(side="left")
        ttk.Button(
            baris_tombol, text="Kosongkan", command=self.kosongkan_file_thermal
        ).pack(side="left", padx=6)
        ttk.Button(
            baris_tombol, text="Editor Format...", command=self.editor_format_thermal
        ).pack(side="right")

        # Folder hasil konversi
        out_frame = ttk.Frame(self.tab_thermal)
        out_frame.pack(fill="x", padx=12, pady=(8, 0))
        ttk.Label(out_frame, text="Folder hasil:").pack(side="left")
        self.ent_folder_thermal = ttk.Entry(out_frame)
        self.ent_folder_thermal.pack(side="left", fill="x", expand=True, padx=6)
        self.ent_folder_thermal.insert(
            0, str(pengaturan_thermal.get("folder_hasil", "") or "")
        )
        ttk.Button(
            out_frame, text="Pilih...", command=self.pilih_folder_hasil_thermal
        ).pack(side="left")
        ttk.Label(
            self.tab_thermal,
            text=(
                "Kosongkan folder hasil = disimpan ke subfolder 'thermal' "
                "di samping PDF asal."
            ),
            font=("Helvetica", 8),
        ).pack(anchor="w", padx=12)

        self.var_simpan_thermal = tk.BooleanVar(
            value=bool(pengaturan_thermal.get("simpan_pdf_thermal", True))
        )
        ttk.Checkbutton(
            self.tab_thermal,
            text=(
                "Simpan file PDF hasil konversi "
                "(matikan = langsung ke antrean cetak)"
            ),
            variable=self.var_simpan_thermal,
        ).pack(anchor="w", padx=12, pady=(6, 0))

        self.var_cetak_thermal = tk.BooleanVar(
            value=bool(pengaturan_thermal.get("cetak_setelah_konversi", True))
        )
        ttk.Checkbutton(
            self.tab_thermal,
            text="Cetak otomatis setelah konversi (pakai printer di bawah)",
            variable=self.var_cetak_thermal,
        ).pack(anchor="w", padx=12, pady=(6, 0))

        # Pengaturan printer: pilihan printer + ketebalan huruf saat dicetak
        printer_frame = ttk.LabelFrame(
            self.tab_thermal, text=" Pengaturan Printer ", padding=8
        )
        printer_frame.pack(fill="x", padx=12, pady=6)

        ttk.Label(printer_frame, text="Printer:").grid(
            row=0, column=0, sticky="w", pady=2
        )
        try:
            daftar_printer = konversi_thermal.daftar_printer()
        except Exception:
            daftar_printer = []
        simpan_printer = str(
            pengaturan_thermal.get("nama_printer", "") or ""
        ).strip()
        pilihan_printer = ["(default Windows)"] + daftar_printer
        if simpan_printer and simpan_printer not in pilihan_printer:
            pilihan_printer.append(simpan_printer)
        self.cmb_printer_thermal = ttk.Combobox(
            printer_frame, values=pilihan_printer, state="readonly", width=30
        )
        self.cmb_printer_thermal.set(simpan_printer or "(default Windows)")
        self.cmb_printer_thermal.grid(row=0, column=1, sticky="w", padx=6, pady=2)

        ttk.Label(printer_frame, text="Ketebalan tulisan:").grid(
            row=1, column=0, sticky="w", pady=2
        )
        tebal_sub = ttk.Frame(printer_frame)
        tebal_sub.grid(row=1, column=1, sticky="w", padx=6, pady=2)
        self._ketebalan_cetak = int(
            ambil_angka(pengaturan_thermal, "ketebalan_cetak", 0, int)
        )
        self.slider_ketebalan = ttk.Scale(
            tebal_sub,
            from_=0,
            to=3,
            value=min(3, max(0, self._ketebalan_cetak)),
            orient="horizontal",
            length=120,
            command=self.update_label_ketebalan,
        )
        self.slider_ketebalan.pack(side="left", padx=(0, 5))
        self.lbl_ketebalan = ttk.Label(
            tebal_sub, text="", font=("Helvetica", 8, "bold")
        )
        self.lbl_ketebalan.pack(side="left")
        self.update_label_ketebalan(self._ketebalan_cetak)

        ttk.Label(
            printer_frame,
            text="Ketebalan menebalkan huruf saat dicetak (0 = normal).",
            font=("Helvetica", 8),
        ).grid(row=2, column=0, columnspan=2, sticky="w")

        aksi_frame = ttk.Frame(self.tab_thermal, padding=10)
        aksi_frame.pack(fill="x")
        self.btn_thermal_mulai = tk.Button(
            aksi_frame,
            text="MULAI KONVERSI & CETAK",
            bg="#2ecc71",
            fg="white",
            font=("Helvetica", 10, "bold"),
            height=2,
            command=self.mulai_thermal,
        )
        self.btn_thermal_mulai.pack(fill="x", pady=4)
        self.btn_thermal_stop = tk.Button(
            aksi_frame,
            text="HENTIKAN",
            bg="#e74c3c",
            fg="white",
            font=("Helvetica", 10, "bold"),
            state="disabled",
            command=self.hentikan_thermal,
        )
        self.btn_thermal_stop.pack(fill="x")

        self.btn_thermal_cetak = tk.Button(
            aksi_frame,
            text="CETAK HASIL KONVERSI",
            bg="#2980b9",
            fg="white",
            font=("Helvetica", 10, "bold"),
            command=self.cetak_hasil_thermal,
        )
        self.btn_thermal_cetak.pack(fill="x", pady=(4, 0))

        ttk.Label(
            self.tab_thermal,
            text=(
                "Cetak hasil: pilih file di daftar = cetak satuan, "
                "tanpa pilihan = cetak semua yang sudah dikonversi."
            ),
            font=("Helvetica", 8),
            wraplength=500,
            justify="left",
        ).pack(anchor="w", padx=12, pady=(6, 0))

        self.lbl_thermal_status = ttk.Label(
            self.tab_thermal,
            text="Belum ada file dipilih.",
            font=("Helvetica", 9, "bold"),
        )
        self.lbl_thermal_status.pack(anchor="w", padx=12, pady=(0, 10))

    def tambah_file_thermal(self):
        """Menambahkan file PDF ke daftar."""
        daftar = filedialog.askopenfilenames(
            title="Pilih PDF nota", filetypes=[("PDF", "*.pdf")]
        )
        self._tambah_ke_daftar(daftar)

    def tambah_folder_thermal(self):
        """Menambahkan semua PDF di folder (termasuk subfolder)."""
        folder = filedialog.askdirectory(title="Pilih folder PDF nota")
        if not folder:
            return
        daftar = []
        for akar, _, file in os.walk(folder):
            for nama in file:
                rendah = nama.lower()
                # Lewati PDF hasil konversi sendiri (termasuk akhiran _thermal_2,
                # _thermal_3 dari nama yang bentrok) agar tidak diproses ulang.
                hasil_sendiri = re.search(r"_thermal(_\d+)?\.pdf$", rendah)
                if rendah.endswith(".pdf") and not hasil_sendiri:
                    daftar.append(os.path.join(akar, nama))
        self._tambah_ke_daftar(sorted(daftar))

    def _tambah_ke_daftar(self, daftar):
        """Memasukkan file ke listbox tanpa duplikat."""
        yang_ada = set(self.lst_pdf.get(0, tk.END))
        for path in sorted(daftar):
            if path and path not in yang_ada:
                self.lst_pdf.insert(tk.END, path)
                yang_ada.add(path)
        jumlah = self.lst_pdf.size()
        self.lbl_thermal_status.config(text=f"{jumlah} file siap diproses.")

    def hapus_file_thermal(self):
        """Menghapus file yang dipilih dari daftar."""
        for indeks in reversed(self.lst_pdf.curselection()):
            self.lst_pdf.delete(indeks)
        self.lbl_thermal_status.config(
            text=f"{self.lst_pdf.size()} file siap diproses."
        )

    def kosongkan_file_thermal(self):
        """Mengosongkan daftar file."""
        self.lst_pdf.delete(0, tk.END)
        self.lbl_thermal_status.config(text="Belum ada file dipilih.")

    def pilih_folder_hasil_thermal(self):
        """Memilih folder hasil konversi."""
        folder = filedialog.askdirectory(title="Pilih folder hasil")
        if folder:
            self.ent_folder_thermal.delete(0, tk.END)
            self.ent_folder_thermal.insert(0, folder)

    def editor_format_thermal(self):
        """Membuka editor semua elemen teks format nota thermal."""
        thermal = dict(self.pengaturan.get("thermal", {}))
        bawaan = PENGATURAN_BAWAAN["thermal"]

        jendela = tk.Toplevel(self.root)
        jendela.title("Editor Format Nota Thermal")
        jendela.geometry("560x640")
        jendela.transient(self.root)
        jendela.attributes("-topmost", True)

        # Area isian yang bisa digulir.
        kanvas = tk.Canvas(jendela, borderwidth=0, highlightthickness=0)
        gulir = ttk.Scrollbar(jendela, orient="vertical", command=kanvas.yview)
        isi = ttk.Frame(kanvas)
        isi.bind(
            "<Configure>",
            lambda e: kanvas.configure(scrollregion=kanvas.bbox("all")),
        )
        kanvas.create_window((0, 0), window=isi, anchor="nw", width=520)
        kanvas.configure(yscrollcommand=gulir.set)
        kanvas.pack(side="left", fill="both", expand=True)
        gulir.pack(side="right", fill="y")

        def gulir_mouse(event):
            kanvas.yview_scroll(int(-event.delta / 120), "units")

        def lepas_mouse(event=None):
            if event is None or event.widget is jendela:
                jendela.unbind_all("<MouseWheel>")

        jendela.bind_all("<MouseWheel>", gulir_mouse)
        jendela.bind("<Destroy>", lepas_mouse)

        kolom_isian = {}
        for judul_bagian, daftar in SKEMA_EDITOR_THERMAL:
            kotak = ttk.LabelFrame(isi, text=f" {judul_bagian} ", padding=8)
            kotak.pack(fill="x", padx=10, pady=6)
            for kunci, label, jenis in daftar:
                ttk.Label(kotak, text=label, font=("Helvetica", 8)).pack(
                    anchor="w", pady=(4, 0)
                )
                nilai = thermal.get(kunci, bawaan.get(kunci, ""))
                if jenis == "peta":
                    wadah = tk.Text(kotak, height=4, font=("Consolas", 9), wrap="none")
                    teks = "\n".join(
                        f"{nama} = {kode}"
                        for nama, kode in (nilai or {}).items()
                    )
                    wadah.insert("1.0", teks)
                elif jenis == "text":
                    wadah = tk.Text(kotak, height=3, font=("Consolas", 9), wrap="word")
                    wadah.insert("1.0", str(nilai or ""))
                else:
                    wadah = ttk.Entry(kotak)
                    wadah.insert(0, "" if nilai is None else str(nilai))
                wadah.pack(fill="x")
                kolom_isian[kunci] = (wadah, jenis)

        tombol = ttk.Frame(jendela, padding=8)
        tombol.pack(side="bottom", fill="x")
        ttk.Button(
            tombol,
            text="Batal",
            command=jendela.destroy,
        ).pack(side="right", padx=(6, 0))
        ttk.Button(
            tombol,
            text="Simpan ke pengaturan.json",
            command=lambda: self._simpan_editor_thermal(jendela, kolom_isian),
        ).pack(side="right")

    def _simpan_editor_thermal(self, jendela, kolom_isian):
        """Menyimpan isian editor ke pengaturan.json."""
        thermal = dict(self.pengaturan.get("thermal", {}))
        for kunci, (wadah, jenis) in kolom_isian.items():
            if jenis in ("text", "peta"):
                nilai = wadah.get("1.0", "end").strip()
            else:
                nilai = wadah.get().strip()

            if jenis == "number":
                try:
                    angka = float(nilai.replace(",", "."))
                except ValueError:
                    messagebox.showwarning(
                        "Nilai tidak valid",
                        f"'{kunci}' harus berupa angka.",
                        parent=jendela,
                    )
                    return
                if angka <= 0:
                    messagebox.showwarning(
                        "Nilai tidak valid",
                        f"'{kunci}' harus lebih besar dari 0.",
                        parent=jendela,
                    )
                    return
                thermal[kunci] = int(angka) if angka == int(angka) else angka
            elif jenis == "peta":
                peta = {}
                for baris in nilai.splitlines():
                    if "=" in baris:
                        nama, kode = baris.split("=", 1)
                        if nama.strip():
                            peta[nama.strip()] = kode.strip()
                thermal[kunci] = peta
            else:
                thermal[kunci] = nilai

        self.pengaturan["thermal"] = thermal
        if not self.simpan_pengaturan():
            return
        jendela.destroy()
        self.lbl_thermal_status.config(
            text="Format nota disimpan ke pengaturan.json."
        )

    def simpan_pengaturan(self):
        """Menulis self.pengaturan ke pengaturan.json."""
        try:
            with open(NAMA_FILE_PENGATURAN, "w", encoding="utf-8") as f:
                json.dump(self.pengaturan, f, indent=2, ensure_ascii=False)
            return True
        except Exception as e:
            messagebox.showerror(
                "Gagal menyimpan",
                f"pengaturan.json tidak bisa ditulis:\n{e}",
            )
            return False

    def hentikan_thermal(self):
        """Menghentikan proses konversi/cetak massal."""
        self._thermal_aktif = False

    def _atur_tombol_thermal(self, aktif):
        """Mengatur tombol tab thermal saat proses berjalan/selesai."""
        kondisi = "disabled" if aktif else "normal"
        self.btn_thermal_mulai.config(state=kondisi)
        self.btn_thermal_cetak.config(state=kondisi)
        self.btn_thermal_stop.config(state="normal" if aktif else "disabled")

    def mulai_thermal(self):
        """Menjalankan konversi + cetak massal di background."""
        if self._thermal_aktif:
            return
        daftar = list(self.lst_pdf.get(0, tk.END))
        if not daftar:
            messagebox.showwarning(
                "Belum Ada File", "Tambahkan file PDF nota terlebih dahulu."
            )
            return

        self._thermal_aktif = True
        self._atur_tombol_thermal(True)

        folder = self.ent_folder_thermal.get().strip()
        simpan = bool(self.var_simpan_thermal.get())
        cetak = bool(self.var_cetak_thermal.get())

        # Pilihan disimpan agar dipakai lagi pada sesi berikutnya.
        thermal = self.pengaturan.setdefault("thermal", {})
        thermal["simpan_pdf_thermal"] = simpan
        thermal["cetak_setelah_konversi"] = cetak
        self._catat_setelan_printer(thermal)
        self.simpan_pengaturan()

        self.log("=" * 45)
        self.log(f"[THERMAL] Memproses {len(daftar)} file PDF nota.")
        if not simpan:
            self.log(
                "[THERMAL] Mode tanpa file: hasil konversi langsung masuk "
                "antrean cetak."
            )
        threading.Thread(
            target=self._kerja_thermal,
            args=(daftar, folder, cetak, simpan),
            daemon=True,
        ).start()

    def _printer_terpilih(self):
        """Nama printer dari combobox; kosong = printer default Windows."""
        nilai = self.cmb_printer_thermal.get().strip()
        return "" if nilai == "(default Windows)" else nilai

    def update_label_ketebalan(self, val):
        """Memperbarui label ketebalan saat slider digeser."""
        nilai = int(round(float(val)))
        self._ketebalan_cetak = nilai
        self.lbl_ketebalan.config(
            text="Normal" if nilai <= 0 else f"+{nilai} tebal"
        )

    def _catat_setelan_printer(self, thermal):
        """Menyimpan pilihan printer & ketebalan ke dict pengaturan thermal."""
        thermal["nama_printer"] = self._printer_terpilih()
        thermal["ketebalan_cetak"] = int(self._ketebalan_cetak)

    def _kerja_thermal(self, daftar, folder, cetak, simpan=True):
        """Worker: konversi tiap PDF, simpan dan/atau langsung cetak."""
        pengaturan = dict(self.pengaturan.get("thermal", {}))
        jeda = max(0.0, ambil_angka(pengaturan, "jeda_antar_cetak", 2))
        berhasil = 0
        gagal = 0
        gagal_cetak = 0
        terpakai = set()  # cegah hasil konversi saling menimpa dalam satu batch
        try:
            for nomor, sumber in enumerate(daftar, 1):
                if not self._thermal_aktif:
                    self.log("[THERMAL] Dihentikan oleh pengguna.")
                    break

                nama = os.path.basename(sumber)
                self._status_thermal(f"{nomor}/{len(daftar)}: {nama}")
                tujuan_folder = folder or os.path.join(
                    os.path.dirname(sumber), "thermal"
                )
                tujuan = konversi_thermal.nama_hasil(
                    sumber, tujuan_folder, terpakai
                )

                # Mode tanpa file: konversi di memori -> langsung ke antrean cetak.
                if not simpan:
                    try:
                        nota, printer = konversi_thermal.konversi_dan_cetak(
                            sumber, pengaturan, pengaturan.get("nama_printer", "")
                        )
                    except OSError as e:
                        gagal_cetak += 1
                        self.log(f"[GAGAL CETAK] {nama}: {e}")
                        continue
                    except Exception as e:  # file rusak / format berbeda
                        gagal += 1
                        self.log(f"[GAGAL] {nama}: {e}")
                        continue
                    berhasil += 1
                    self.log(
                        f"[{nomor}/{len(daftar)}] {nama} -> cetak langsung "
                        f"({len(nota.get('items') or [])} item) ke {printer}"
                    )
                    time.sleep(jeda)
                    continue

                try:
                    nota = konversi_thermal.konversi(sumber, tujuan, pengaturan)
                except Exception as e:  # file rusak / format berbeda
                    gagal += 1
                    self.log(f"[GAGAL] {nama}: {e}")
                    continue

                berhasil += 1
                self.log(
                    f"[{nomor}/{len(daftar)}] {nama} -> "
                    f"{os.path.basename(tujuan)} "
                    f"({len(nota.get('items') or [])} item)"
                )

                if cetak:
                    try:
                        printer = konversi_thermal.cetak_pdf(
                            tujuan,
                            pengaturan.get("nama_printer", ""),
                            int(pengaturan.get("ketebalan_cetak", 0) or 0),
                        )
                        self.log(f"[CETAK] -> {printer}")
                    except OSError as e:
                        gagal_cetak += 1
                        self.log(
                            f"[GAGAL CETAK] {os.path.basename(tujuan)}: {e}"
                        )
                    time.sleep(jeda)
        finally:
            self._thermal_aktif = False
            if simpan:
                self.log(
                    f"[SELESAI] Konversi berhasil {berhasil} file, gagal "
                    f"{gagal}; cetak gagal {gagal_cetak}."
                )
            else:
                self.log(
                    f"[SELESAI] Cetak langsung berhasil {berhasil} file, "
                    f"gagal {gagal}."
                )
            self._ui_queue.put(self._selesai_thermal)

    def _status_thermal(self, teks):
        """Memperbarui label status dari thread pekerja."""
        self._ui_queue.put(
            lambda t=teks: self.lbl_thermal_status.config(text=t)
        )

    def _selesai_thermal(self):
        """Mengembalikan tombol tab thermal setelah proses selesai."""
        self._atur_tombol_thermal(False)
        self.lbl_thermal_status.config(text="Selesai.")

    def cetak_hasil_thermal(self):
        """Mencetak PDF thermal hasil konversi (terpilih atau semua)."""
        if self._thermal_aktif:
            return
        semua = list(self.lst_pdf.get(0, tk.END))
        pilihan = [self.lst_pdf.get(i) for i in self.lst_pdf.curselection()]
        daftar = pilihan or semua
        if not daftar:
            messagebox.showwarning(
                "Belum Ada File", "Tambahkan file PDF nota terlebih dahulu."
            )
            return

        folder = self.ent_folder_thermal.get().strip()
        tujuan = []
        terpakai = set()
        for sumber in daftar:
            folder_tujuan = folder or os.path.join(
                os.path.dirname(sumber), "thermal"
            )
            tujuan.append(
                konversi_thermal.nama_hasil(sumber, folder_tujuan, terpakai)
            )

        if not any(os.path.exists(path) for path in tujuan):
            messagebox.showwarning(
                "Belum Dikonversi",
                "PDF thermal hasil konversi belum ada. Jalankan konversi dulu.",
            )
            return

        self._thermal_aktif = True
        self._atur_tombol_thermal(True)
        thermal = self.pengaturan.setdefault("thermal", {})
        self._catat_setelan_printer(thermal)
        self.simpan_pengaturan()
        self.log("=" * 45)
        self.log(f"[CETAK] Mencetak {len(tujuan)} file hasil konversi.")
        threading.Thread(
            target=self._kerja_cetak, args=(tujuan,), daemon=True
        ).start()

    def _kerja_cetak(self, tujuan):
        """Worker: mencetak PDF thermal hasil konversi."""
        pengaturan = dict(self.pengaturan.get("thermal", {}))
        jeda = max(0.0, ambil_angka(pengaturan, "jeda_antar_cetak", 2))
        berhasil = 0
        gagal = 0
        try:
            for nomor, path in enumerate(tujuan, 1):
                if not self._thermal_aktif:
                    self.log("[CETAK] Dihentikan oleh pengguna.")
                    break

                nama = os.path.basename(path)
                if not os.path.exists(path):
                    gagal += 1
                    self.log(f"[LEWATI] {nama}: belum dikonversi.")
                    continue

                self._status_thermal(f"{nomor}/{len(tujuan)}: {nama}")
                try:
                    printer = konversi_thermal.cetak_pdf(
                        path,
                        pengaturan.get("nama_printer", ""),
                        int(pengaturan.get("ketebalan_cetak", 0) or 0),
                    )
                    berhasil += 1
                    self.log(f"[CETAK] {nama} -> {printer}")
                except OSError as e:
                    gagal += 1
                    self.log(f"[GAGAL CETAK] {nama}: {e}")
                time.sleep(jeda)
        finally:
            self._thermal_aktif = False
            self.log(f"[SELESAI] Cetak berhasil {berhasil}, gagal {gagal}.")
            self._ui_queue.put(self._selesai_thermal)

    def saat_jendela_diperkecil(self, event=None):
        """Matikan always-on-top saat jendela di-minimize."""
        if self.root.state() == "iconic":
            self.root.attributes("-topmost", False)

    def saat_jendela_dipulihkan(self, event=None):
        """Pulihkan always-on-top sesuai pilihan di tab Pengaturan."""
        self.root.attributes("-topmost", self._always_on_top)

    # ------------------------------------------------------------------
    # TAB PENGATURAN
    # ------------------------------------------------------------------
    def create_tab_pengaturan(self):
        """Tab pengaturan tampilan; pilihan disimpan ke pengaturan.json."""
        self.tab_pengaturan = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_pengaturan, text=" Pengaturan ")

        tampilan = ttk.LabelFrame(
            self.tab_pengaturan, text=" Tampilan Jendela ", padding=12
        )
        tampilan.pack(fill="x", padx=15, pady=10)

        self.var_always_on_top = tk.BooleanVar(value=self._always_on_top)
        ttk.Checkbutton(
            tampilan,
            text="Always On Top: jendela selalu di depan jendela lain",
            variable=self.var_always_on_top,
            command=self.ubah_always_on_top,
        ).pack(anchor="w")

        ttk.Label(
            tampilan,
            text=(
                "Aktif: jendela aplikasi tidak tertutup jendela lain, sehingga "
                "tombol HENTIKAN selalu terlihat.\n"
                "Tidak aktif: jendela bisa tertutup jendela lain seperti biasa."
            ),
            foreground="#777777",
            wraplength=440,
            justify="left",
        ).pack(anchor="w", pady=(6, 0))

        # --- Konversi tabel PDF ke Excel ---
        konversi = ttk.LabelFrame(
            self.tab_pengaturan, text=" Konversi PDF ke Excel ", padding=12
        )
        konversi.pack(fill="x", padx=15, pady=(0, 10))

        ttk.Label(
            konversi,
            text=(
                "Tabel di dalam PDF disalin ke Excel dengan format kolom tetap: "
                "NO | PRODUK ID | NAMA PROD | HARGA | FISIK | TOTAL. Satu "
                "sheet per berkas PDF, semua halaman berurutan di bawah satu "
                "judul kolom, kolom dicocokkan dari nama judulnya, dan angka "
                "diformat ribuan.\n"
                "PDF hasil scan (berupa gambar) ikut dibaca dengan OCR, jadi "
                "prosesnya lebih lama - lihat Log Aktivitas.\n"
                "Halaman yang dikonversi bisa dibatasi, mis. 3 sampai 7."
            ),
            foreground="#777777",
            wraplength=440,
            justify="left",
        ).pack(anchor="w")

        rentang = ttk.Frame(konversi)
        rentang.pack(fill="x", pady=(8, 0))
        ttk.Label(rentang, text="Halaman:").pack(side="left")
        self.ent_pdf_mulai = ttk.Entry(rentang, width=5)
        self.ent_pdf_mulai.insert(0, "1")
        self.ent_pdf_mulai.pack(side="left", padx=(6, 0))
        ttk.Label(rentang, text="sampai").pack(side="left", padx=4)
        self.ent_pdf_akhir = ttk.Entry(rentang, width=5)
        self.ent_pdf_akhir.pack(side="left")
        ttk.Label(
            rentang,
            text="(kosong = semua halaman)",
            foreground="#777777",
        ).pack(side="left", padx=(6, 0))

        self._pdf_excel_berkas = []
        baris_tombol = ttk.Frame(konversi)
        baris_tombol.pack(fill="x", pady=(6, 0))
        self.btn_pdf_pilih = ttk.Button(
            baris_tombol,
            text="Pilih berkas PDF...",
            command=self.pilih_pdf_excel,
        )
        self.btn_pdf_pilih.pack(side="left")
        self.btn_pdf_konversi = ttk.Button(
            baris_tombol,
            text="Konversi ke Excel...",
            state="disabled",
            command=self.jalankan_konversi_pdf_excel,
        )
        self.btn_pdf_konversi.pack(side="left", padx=(8, 0))

        self.lbl_pdf_excel = ttk.Label(
            konversi,
            text="Belum ada berkas PDF dipilih.",
            wraplength=440,
            justify="left",
        )
        self.lbl_pdf_excel.pack(anchor="w", pady=(8, 0))

    def ubah_always_on_top(self):
        """Menerapkan pilihan Always On Top dan menyimpannya."""
        self._always_on_top = bool(self.var_always_on_top.get())
        self.root.attributes("-topmost", self._always_on_top)
        self.pengaturan["always_on_top"] = self._always_on_top
        if self.simpan_pengaturan():
            self.log(
                "Always On Top "
                + ("diaktifkan." if self._always_on_top else "dimatikan.")
            )

    # ------------------------------------------------------------------
    # KONVERSI PDF KE EXCEL (tab Pengaturan)
    # ------------------------------------------------------------------
    def pilih_pdf_excel(self):
        """Memilih satu/lebih berkas PDF yang tabelnya dijadikan Excel."""
        if pdf_ke_excel is None:
            messagebox.showerror(
                "Modul tidak ditemukan",
                "Berkas 'pdf_ke_excel.py' tidak bisa dimuat.\n\n"
                "Letakkan berkas itu di folder aplikasi ini, lalu jalankan "
                "launch.bat agar pustakanya ikut terpasang.",
            )
            return
        berkas = filedialog.askopenfilenames(
            title="Pilih berkas PDF",
            filetypes=[("Berkas PDF", "*.pdf"), ("Semua berkas", "*.*")],
        )
        if not berkas:
            return
        self._pdf_excel_berkas = list(berkas)
        nama = [os.path.basename(b) for b in self._pdf_excel_berkas]
        tampil = ", ".join(nama[:2])
        if len(nama) > 2:
            tampil += f" dan {len(nama) - 2} berkas lain"
        self.lbl_pdf_excel.config(
            text=f"{len(nama)} berkas dipilih: {tampil}"
        )
        self.btn_pdf_konversi.config(state="normal")

    def jalankan_konversi_pdf_excel(self):
        """Meminta lokasi simpan, lalu mengonversi di latar belakang."""
        if not self._pdf_excel_berkas:
            return
        try:
            halaman_awal, halaman_akhir = pdf_ke_excel.urai_rentang(
                f"{self.ent_pdf_mulai.get().strip() or '1'}-"
                f"{self.ent_pdf_akhir.get().strip()}"
            )
        except ValueError as e:
            messagebox.showwarning("Rentang Halaman", str(e))
            return
        awal = os.path.splitext(os.path.basename(self._pdf_excel_berkas[0]))[0]
        tujuan = filedialog.asksaveasfilename(
            title="Simpan hasil sebagai Excel",
            defaultextension=".xlsx",
            initialfile=f"{awal}-tabel.xlsx",
            filetypes=[("Berkas Excel", "*.xlsx")],
        )
        if not tujuan:
            return
        self.btn_pdf_pilih.config(state="disabled")
        self.btn_pdf_konversi.config(state="disabled")
        self.lbl_pdf_excel.config(text="Mengonversi... lihat Log Aktivitas.")
        threading.Thread(
            target=self._proses_konversi_pdf_excel,
            args=(list(self._pdf_excel_berkas), tujuan, halaman_awal, halaman_akhir),
            daemon=True,
        ).start()

    def _proses_konversi_pdf_excel(
        self, berkas, tujuan, halaman_awal=None, halaman_akhir=None
    ):
        """Thread pekerja: konversi PDF -> Excel, lalu lapor ke UI."""
        try:
            info = pdf_ke_excel.konversi_berkas(
                berkas,
                tujuan,
                log=self.log,
                halaman_awal=halaman_awal,
                halaman_akhir=halaman_akhir,
            )
            pesan = (
                f"Selesai: {info['baris']} baris data dari {info['berkas']} "
                f"berkas PDF ({info['halaman']} halaman, {info['tabel']} tabel)."
            )
            self.log(f"[XLSX] {pesan} {tujuan}")
            self._ui_queue.put(
                lambda: self._selesai_konversi_pdf_excel(pesan, tujuan)
            )
        except Exception as e:
            self._log_gagal_konversi(e)

    def _log_gagal_konversi(self, e):
        """Mencatat kegagalan konversi dan mengembalikan tombol."""
        pesan = f"Gagal: {e}"
        self.log(f"[GAGAL] Konversi PDF ke Excel - {e}")
        self._ui_queue.put(
            lambda: self._selesai_konversi_pdf_excel(pesan, None)
        )

    def _selesai_konversi_pdf_excel(self, pesan, tujuan):
        """Mengembalikan tombol dan menampilkan hasil konversi."""
        self.btn_pdf_pilih.config(state="normal")
        self.btn_pdf_konversi.config(
            state="normal" if self._pdf_excel_berkas else "disabled"
        )
        self.lbl_pdf_excel.config(text=pesan)
        if tujuan:
            messagebox.showinfo(
                "Konversi selesai", f"{pesan}\n\nBerkas: {tujuan}"
            )
        else:
            messagebox.showerror("Konversi gagal", pesan)

    def _simpan_rentang_transaksi(self, event=None):
        """Menyimpan nomor transaksi awal & akhir agar dipakai lagi nanti."""
        try:
            no_awal = int(self.ent_no_awal.get().strip())
            no_akhir = int(self.ent_no_akhir.get().strip())
        except ValueError:
            return  # biarkan nilai lama; input belum valid
        if no_awal <= 0 or no_akhir < no_awal:
            return
        if (
            self.pengaturan.get("no_transaksi_awal") == no_awal
            and self.pengaturan.get("no_transaksi_akhir") == no_akhir
        ):
            return
        self.pengaturan["no_transaksi_awal"] = no_awal
        self.pengaturan["no_transaksi_akhir"] = no_akhir
        self.simpan_pengaturan()

    def update_jumlah_transaksi(self, event=None):
        """Menghitung jumlah transaksi dari rentang no. awal sampai no. akhir."""
        try:
            no_awal = int(self.ent_no_awal.get().strip())
            no_akhir = int(self.ent_no_akhir.get().strip())
            jumlah = no_akhir - no_awal + 1 if no_akhir >= no_awal else 0
            self.lbl_jumlah_transaksi.config(text=str(jumlah) if jumlah > 0 else "-")
        except ValueError:
            self.lbl_jumlah_transaksi.config(text="-")

    def update_label_speed(self, val):
        """Mengubah teks label saat slider kecepatan digeser"""
        val_float = float(val)
        self._delay_multiplier = val_float
        if val_float <= 0.4:
            txt = f"Sangat Cepat ({val_float:.1f}x)"
        elif val_float <= 0.7:
            txt = f"Cepat ({val_float:.1f}x)"
        elif val_float <= 1.1:
            txt = f"Sedang ({val_float:.1f}x)"
        else:
            txt = f"Lambat ({val_float:.1f}x)"
        self.lbl_speed_val.config(text=txt)

    def _simpan_kecepatan(self, event=None):
        """Menyimpan kecepatan respon ke pengaturan.json."""
        nilai = round(float(self._delay_multiplier), 2)
        if abs(ambil_angka(self.pengaturan, "kecepatan_respon", -1) - nilai) < 0.001:
            return
        self.pengaturan["kecepatan_respon"] = nilai
        self.simpan_pengaturan()

    def get_delay_multiplier(self):
        """Mengambil faktor pengali jeda waktu (thread-safe)."""
        return self._delay_multiplier

    # ------------------------------------------------------------------
    # UPDATE UI DARI THREAD PEKERJA (THREAD-SAFE)
    # ------------------------------------------------------------------
    def _proses_ui_queue(self):
        """Menjalankan pembaruan UI yang dikirim dari thread pekerja."""
        try:
            while True:
                aksi = self._ui_queue.get_nowait()
                try:
                    aksi()
                except Exception:
                    pass
        except queue.Empty:
            pass
        self.root.after(100, self._proses_ui_queue)

    def log(self, pesan):
        """Menampilkan pesan ke log dan (opsional) menulisnya ke file."""
        self._ui_queue.put(lambda p=pesan: self._tampilkan_log(p))
        if self.pengaturan.get("simpan_log_file", True):
            try:
                with self._log_lock:
                    with open(NAMA_FILE_LOG, "a", encoding="utf-8") as f:
                        f.write(
                            f"[{datetime.now():%Y-%m-%d %H:%M:%S}] {pesan}\n"
                        )
            except Exception:
                pass

    def _tampilkan_log(self, pesan):
        self.txt_log.config(state="normal")
        self.txt_log.insert(tk.END, pesan + "\n")
        self.txt_log.see(tk.END)
        self.txt_log.config(state="disabled")

    # ------------------------------------------------------------------
    # KONFIGURASI & PROGRES
    # ------------------------------------------------------------------
    def muat_progres(self):
        """Memuat progres terakhir yang belum selesai (jika ada)."""
        if not os.path.exists(NAMA_FILE_PROGRES):
            return None
        try:
            with open(NAMA_FILE_PROGRES, "r", encoding="utf-8") as f:
                data = json.load(f)
            wajib = ("tanggal", "no_awal", "no_akhir", "no_terakhir")
            if not isinstance(data, dict) or any(k not in data for k in wajib):
                return None
            return data
        except Exception:
            return None

    def simpan_progres(self):
        """Menulis progres ke disk."""
        if not self.progres:
            return
        try:
            with open(NAMA_FILE_PROGRES, "w", encoding="utf-8") as f:
                json.dump(self.progres, f, indent=2, ensure_ascii=False)
        except Exception:
            pass

    def siapkan_progres(self, tanggal_iso, no_awal, no_akhir):
        """Membuat catatan progres baru sebelum proses dimulai."""
        self.progres = {
            "tanggal": tanggal_iso,
            "no_awal": no_awal,
            "no_akhir": no_akhir,
            "no_terakhir": no_awal - 1,
            "selesai": False,
            "terakhir_update": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
        with self._progres_lock:
            self.simpan_progres()

    def catat_progres(self, no_terakhir, selesai=False):
        """Mencatat nomor transaksi terakhir yang berhasil."""
        if not self.progres:
            return
        with self._progres_lock:
            self.progres["no_terakhir"] = no_terakhir
            self.progres["selesai"] = selesai
            self.progres["terakhir_update"] = datetime.now().strftime(
                "%Y-%m-%d %H:%M:%S"
            )
            self.simpan_progres()

    def perbarui_tombol_resume(self):
        """Mengaktifkan/menonaktifkan tombol Lanjutkan sesuai progres."""
        data = self.progres
        if not data:
            self.btn_resume.config(state="disabled", text="LANJUTKAN PROSES")
            return
        try:
            no_lanjut = int(data["no_terakhir"]) + 1
            no_akhir = int(data["no_akhir"])
        except (KeyError, TypeError, ValueError):
            self.btn_resume.config(state="disabled", text="LANJUTKAN PROSES")
            return

        if data.get("selesai") or no_lanjut > no_akhir:
            self.btn_resume.config(state="disabled", text="LANJUTKAN PROSES")
            return

        self.btn_resume.config(
            state="normal", text=f"LANJUTKAN PROSES (dari {no_lanjut})"
        )

    def lanjutkan_proses(self):
        """Mengisi form dari progres terakhir lalu memulai proses."""
        if self.is_running or not self.progres:
            return

        try:
            no_lanjut = int(self.progres["no_terakhir"]) + 1
            no_akhir = int(self.progres["no_akhir"])
            tanggal = datetime.strptime(self.progres["tanggal"], "%Y-%m-%d").date()
        except (KeyError, TypeError, ValueError):
            messagebox.showwarning(
                "Progres Tidak Valid", "Data progres tidak bisa dibaca."
            )
            return

        if no_lanjut > no_akhir:
            messagebox.showinfo(
                "Sudah Selesai", "Seluruh rentang transaksi sudah diproses."
            )
            return

        self.cal_tanggal.set_date(tanggal)
        self.ent_no_awal.delete(0, tk.END)
        self.ent_no_awal.insert(0, str(no_lanjut))
        self.ent_no_akhir.delete(0, tk.END)
        self.ent_no_akhir.insert(0, str(no_akhir))
        self.update_jumlah_transaksi()

        self.log("=" * 45)
        self.log(f"[RESUME] Melanjutkan dari transaksi {no_lanjut} sampai {no_akhir}.")
        self.log(
            f"PILIH/KLIK BARIS TRANSAKSI {no_lanjut} DI TABEL SEBELUM HITUNG MUNDUR SELESAI!"
        )
        self.log("=" * 45)
        self.mulai_proses()

    # ------------------------------------------------------------------
    # KONTROL PROSES
    # ------------------------------------------------------------------
    def baca_input(self):
        """Membaca dan memvalidasi input. Mengembalikan (awal, akhir) atau None."""
        try:
            no_awal = int(self.ent_no_awal.get().strip())
            no_akhir = int(self.ent_no_akhir.get().strip())
        except ValueError:
            messagebox.showerror(
                "Error Input", "No. Transaksi awal dan akhir harus berupa angka!"
            )
            return None

        if no_awal <= 0 or no_akhir < no_awal:
            messagebox.showerror(
                "Error Input",
                "No. Transaksi akhir harus lebih besar atau sama dengan no. awal!",
            )
            return None

        # Rentang yang valid langsung diingat untuk sesi berikutnya.
        self._simpan_rentang_transaksi()
        return no_awal, no_akhir

    def pilih_folder_pdf(self, tanggal_iso):
        """Menentukan folder tujuan PDF untuk tanggal tertentu.

        Bila folder tanggal itu sudah diingat (dan masih ada), dialog
        dilewati. Mengembalikan path folder, atau string kosong bila pengguna
        membatalkan dialog (otomatisasi tidak dijalankan).
        """
        diingat = self.folder_pdf_untuk(tanggal_iso)
        if diingat and not self.pengaturan.get("tanya_folder_setiap_kali", False):
            self.pengaturan["folder_pdf"] = diingat
            self.log(
                f"[INFO] Folder PDF tanggal {tanggal_iso} sudah diingat: {diingat}"
            )
            return diingat

        awal = diingat or str(self.pengaturan.get("folder_pdf", "") or "").strip()
        awal = os.path.expanduser(awal)
        if not os.path.isdir(awal):
            awal = os.path.expanduser("~")

        folder = filedialog.askdirectory(
            title=f"Pilih folder penyimpanan file PDF ({tanggal_iso})",
            initialdir=awal,
            mustexist=True,
        )
        if not folder:
            self.log(
                "[INFO] Folder penyimpanan tidak dipilih. "
                "Otomatisasi dibatalkan."
            )
            return ""

        folder = os.path.normpath(os.path.abspath(folder))
        self.pengaturan["folder_pdf"] = folder
        peta = self.pengaturan.get("folder_pdf_per_tanggal")
        if not isinstance(peta, dict):
            peta = {}
        peta[tanggal_iso] = folder
        self.pengaturan["folder_pdf_per_tanggal"] = peta
        self.simpan_pengaturan()
        self.update_folder_pdf_label()
        self.log(
            f"[INFO] Folder penyimpanan PDF tanggal {tanggal_iso}: {folder}"
        )
        return folder

    def folder_pdf_untuk(self, tanggal_iso):
        """Folder yang diingat untuk satu tanggal (kosong bila belum/tiada)."""
        peta = self.pengaturan.get("folder_pdf_per_tanggal")
        if not isinstance(peta, dict):
            return ""
        folder = str(peta.get(tanggal_iso, "") or "").strip()
        folder = os.path.expanduser(folder)
        return folder if folder and os.path.isdir(folder) else ""

    def tanggal_iso_terpilih(self):
        """Tanggal pada kalender dalam format ISO (dipakai sebagai kunci)."""
        return self.cal_tanggal.get_date().strftime("%Y-%m-%d")

    def update_folder_pdf_label(self, event=None):
        """Menampilkan folder PDF yang diingat untuk tanggal terpilih."""
        if not hasattr(self, "lbl_folder_pdf"):
            return
        folder = self.folder_pdf_untuk(self.tanggal_iso_terpilih())
        if folder:
            teks = f"{folder}  (dialog dilewati)"
        else:
            teks = "belum diatur - dialog folder akan muncul"
        self.lbl_folder_pdf.config(text=teks)

    def _ubah_tanya_folder(self):
        """Menyimpan pilihan 'tanyakan folder setiap kali mulai'."""
        self.pengaturan["tanya_folder_setiap_kali"] = bool(
            self.var_tanya_folder.get()
        )
        self.simpan_pengaturan()
        self.update_folder_pdf_label()

    def mulai_proses(self):
        """Menjalankan proses di background thread agar GUI tidak membeku."""
        if self.is_running:
            return

        data = self.baca_input()
        if not data:
            return
        no_awal, no_akhir = data

        tanggal_target = self.cal_tanggal.get_date()
        tanggal_iso = tanggal_target.strftime("%Y-%m-%d")
        tanggal = tanggal_target.strftime("%d-%m-%y")

        # Folder tujuan PDF ditentukan sebelum otomatisasi dimulai; dilewati
        # bila folder tanggal tersebut sudah diingat.
        if not self.pilih_folder_pdf(tanggal_iso):
            return
        self.is_running = True
        self.btn_start.config(state="disabled")
        self.btn_stop.config(state="normal")
        self.btn_resume.config(state="disabled")
        self.siapkan_progres(tanggal_iso, no_awal, no_akhir)

        thread = threading.Thread(
            target=self.jalankan_otomatisasi,
            args=(tanggal, no_awal, no_akhir, tanggal_target),
            daemon=True,
        )
        thread.start()

    def hentikan_proses(self):
        """Menghentikan siklus otomatisasi."""
        self.is_running = False
        self.log("[INFO] Menghentikan proses otomatisasi...")
        if threading.current_thread() is threading.main_thread():
            self._set_ui_berhenti()
        else:
            self._ui_queue.put(self._set_ui_berhenti)

    def _set_ui_berhenti(self):
        self.btn_start.config(state="normal")
        self.btn_stop.config(state="disabled")
        self.perbarui_tombol_resume()

    # ------------------------------------------------------------------
    # DETEKSI GAMBAR
    # ------------------------------------------------------------------
    def cari_gambar(self, nama_gambar):
        """Mencari gambar di layar dengan beberapa percobaan."""
        confidence = ambil_angka(self.pengaturan, "confidence_gambar", 0.8)
        percobaan = max(
            1, ambil_angka(self.pengaturan, "percobaan_deteksi", 3, int)
        )

        # Tanpa OpenCV, argumen confidence membuat pencarian selalu error.
        opsi = {"confidence": confidence} if OPENCV_TERSEDIA else {}

        for i in range(percobaan):
            try:
                lokasi = pyautogui.locateOnScreen(nama_gambar, **opsi)
                if lokasi:
                    return lokasi
            except Exception as e:
                self.log(f"[ERROR] Gagal mendeteksi {nama_gambar}: {e}")
                return None
            if i < percobaan - 1:
                time.sleep(0.4)
        return None

    def simpan_screenshot_debug(self, label):
        """Menyimpan screenshot saat tombol gagal ditemukan."""
        if not self.pengaturan.get("simpan_screenshot_gagal", True):
            return
        nama = f"debug_{label}_{datetime.now():%Y%m%d_%H%M%S}.png"
        try:
            pyautogui.screenshot(nama)
            self.log(f"[INFO] Screenshot layar disimpan: {nama}")
        except Exception:
            pass

    # ------------------------------------------------------------------
    # PENANTIAN ADAPTIF (menggantikan jeda tetap)
    # ------------------------------------------------------------------
    def cek_jendela_aktif(self):
        """Apakah pengecekan judul jendela bisa dan ingin dilakukan."""
        return JUDUL_JENDELA_TERSEDIA and bool(
            self.pengaturan.get("cek_jendela", True)
        )

    def tunggu_gambar(self, nama_gambar, keterangan):
        """Menunggu gambar muncul di layar sampai batas waktu."""
        timeout = max(1.0, ambil_angka(self.pengaturan, "timeout_tombol", 20))
        batas = time.time() + timeout
        while self.is_running and time.time() < batas:
            lokasi = self.cari_gambar(nama_gambar)
            if lokasi:
                return lokasi
            time.sleep(0.2)
        if self.is_running:
            self.log(
                f"[PERINGATAN] {keterangan} tidak muncul dalam {timeout:.0f} detik."
            )
        return None

    def tunggu_jendela_berubah(self, judul_sebelum, keterangan, pola=None):
        """Menunggu jendela aktif berganti menjadi dialog yang diharapkan.

        `pola` membatasi judul yang diterima (mis. hanya dialog simpan), supaya
        jendela lain seperti GUI automasi ini tidak dianggap sebagai dialog.
        """
        timeout = max(1.0, ambil_angka(self.pengaturan, "timeout_jendela", 20))
        batas = time.time() + timeout
        while self.is_running and time.time() < batas:
            if pola:
                # Dialog bisa terbuka tanpa memegang fokus, jadi cari di semua
                # jendela yang terlihat (bukan hanya jendela aktif).
                for judul in daftar_judul_jendela() or []:
                    if (
                        judul != judul_sebelum
                        and judul != self._judul_gui
                        and any(p in judul.lower() for p in pola)
                    ):
                        return judul
            else:
                judul = judul_jendela_aktif()
                if judul and judul != judul_sebelum and judul != self._judul_gui:
                    return judul
            time.sleep(0.2)
        if self.is_running:
            self.log(
                f"[PERINGATAN] {keterangan} tidak terdeteksi dalam "
                f"{timeout:.0f} detik."
            )
        return None

    def tunggu_jendela_baru(self, judul_sebelum, keterangan):
        """Menunggu jendela yang belum ada sebelum aksi terakhir.

        Hanya jendela baru yang diterima, sehingga jendela aplikasi Java atau
        GUI automasi tidak mungkin dikira sebagai jendela preview. Kesalahan
        itu membuat preview dianggap masih terbuka padahal PDF sudah tersimpan.
        """
        timeout = max(1.0, ambil_angka(self.pengaturan, "timeout_jendela", 20))
        batas = time.time() + timeout
        while self.is_running and time.time() < batas:
            for judul in daftar_judul_jendela() or []:
                if (
                    judul
                    and judul != self._judul_gui
                    and judul not in judul_sebelum
                ):
                    return judul
            time.sleep(0.2)
        if self.is_running:
            self.log(
                f"[PERINGATAN] {keterangan} tidak terdeteksi dalam "
                f"{timeout:.0f} detik."
            )
        return None

    def tunggu_fokus(self, judul_target, keterangan):
        """Memberi waktu dialog siap, lalu memastikan fokus masih di sana.

        Mencegah ketikan masuk ke jendela lain saat aplikasi Java lambat atau
        saat dialog belum selesai dimuat.
        """
        if not self.cek_jendela_aktif():
            return True
        time.sleep(
            max(0.0, ambil_angka(self.pengaturan, "jeda_dialog_siap", 0.6))
            * self.get_delay_multiplier()
        )
        judul = judul_jendela_aktif()
        if not judul or judul == judul_target:
            return True

        # Fokus bisa direbut jendela lain (mis. GUI automasi yang always-on-top).
        self.log(
            f"[INFO] Fokus ada di '{judul}'. Mengembalikan fokus ke "
            f"{keterangan}..."
        )
        if fokuskan_jendela(judul_target) or klik_judul_jendela(judul_target):
            time.sleep(0.4 * self.get_delay_multiplier())
            judul = judul_jendela_aktif()
            if not judul or judul == judul_target:
                return True

        self.log(
            f"[GAGAL] Fokus tetap di '{judul}', bukan {keterangan}. "
            "Ketikan dibatalkan agar tidak masuk ke jendela lain."
        )
        self.simpan_screenshot_debug("fokus_berpindah")
        return False

    def tunggu_jendela_tertutup(self, judul, keterangan):
        """Menunggu jendela dengan judul tertentu hilang dari layar."""
        timeout = max(
            1.0, ambil_angka(self.pengaturan, "timeout_tutup_jendela", 10)
        )
        batas = time.time() + timeout
        while self.is_running and time.time() < batas:
            daftar = daftar_judul_jendela()
            if daftar is None:
                return True  # tidak bisa diperiksa -> jangan menghalangi alur
            if judul not in daftar:
                return True
            time.sleep(0.2)
        if self.is_running:
            self.log(
                f"[PERINGATAN] {keterangan} masih terbuka setelah "
                f"{timeout:.0f} detik."
            )
        return False

    def hapus_pdf_lama(self, nama_file_saja):
        """FORCE OVERWRITE: hapus file PDF lama dengan nama yang sama.

        Proses yang sedang berjalan adalah sumber kebenaran. File lama dihapus
        lebih dulu supaya file hasil proses ini menimpa file lama tanpa dialog
        timpa Windows. Mengembalikan True bila file lama dihapus.
        """
        folder = str(self.pengaturan.get("folder_pdf", "") or "").strip()
        if not folder:
            return False
        jalur = os.path.join(
            os.path.expanduser(folder), f"{nama_file_saja}.pdf"
        )
        if not os.path.exists(jalur):
            return False
        for _ in range(3):
            try:
                os.remove(jalur)
                self.log(f"[TIMPA] File lama dihapus: {nama_file_saja}.pdf")
                return True
            except OSError:
                time.sleep(0.3)
        self.log(
            f"[PERINGATAN] File lama '{nama_file_saja}.pdf' tidak bisa "
            "dihapus (mungkin sedang dibuka). Dialog timpa akan diterima "
            "otomatis."
        )
        return False

    def konfirmasi_timpa_file(self, judul_save):
        """Menerima dialog 'file sudah ada' bawaan Windows bila muncul.

        Dialog bisa muncul sedikit terlambat setelah Enter, jadi ditunggu
        sebentar. Jendela apa pun yang bukan dialog simpan / aplikasi / GUI
        dianggap dialog konfirmasi timpa.
        """
        if not self.cek_jendela_aktif():
            return
        batas = time.time() + 1.0
        while self.is_running and time.time() < batas:
            judul = judul_jendela_aktif()
            if (
                judul
                and judul != judul_save
                and judul not in (
                    self._judul_aplikasi,
                    self._judul_gui,
                    self._judul_preview,
                )
            ):
                self.log(
                    f"[INFO] Dialog konfirmasi timpa terdeteksi ('{judul}'), "
                    "menekan Enter untuk menerima."
                )
                pyautogui.press('enter')
                time.sleep(0.5 * self.get_delay_multiplier())
                return
            time.sleep(0.1)

    def stempel_pdf(self, nama_file_saja):
        """Ukuran + waktu ubah berkas PDF tujuan (None bila belum ada)."""
        folder = str(self.pengaturan.get("folder_pdf", "") or "").strip()
        if not folder:
            return None
        jalur = os.path.join(os.path.expanduser(folder), f"{nama_file_saja}.pdf")
        try:
            info = os.stat(jalur)
            return (info.st_size, info.st_mtime_ns)
        except OSError:
            return None

    def verifikasi_pdf(self, nama_file_saja, stempel_awal=None):
        """Memastikan PDF tujuan benar-benar baru tersimpan.

        Keberadaan berkas saja tidak cukup: bila percobaan sebelumnya sempat
        membuat berkas, penyimpanan yang gagal akan tampak berhasil. Karena itu
        berkas harus valid dan (bila `stempel_awal` diberikan) berubah ukuran
        atau waktu ubahnya dibanding sebelum proses.

        Jasper menulis berkas beberapa saat setelah dialog simpan tertutup,
        jadi keberadaan berkas ditunggu (bukan diperiksa sekali) dan ukurannya
        harus sudah stabil sebelum dianggap selesai.
        """
        if not self.pengaturan.get("verifikasi_file", True):
            return True
        folder = str(self.pengaturan.get("folder_pdf", "") or "").strip()
        if not folder:
            return True  # folder belum diisi -> tidak bisa diverifikasi

        tunggu = max(
            0.0, ambil_angka(self.pengaturan, "timeout_verifikasi_file", 6)
        )
        batas = time.time() + tunggu
        while True:
            stempel = self.stempel_pdf(nama_file_saja)
            if (
                stempel
                and stempel[0] > 0
                and (stempel_awal is None or stempel != stempel_awal)
            ):
                # Pastikan penulisan sudah selesai: ukuran/waktu tidak berubah.
                time.sleep(0.3)
                if self.stempel_pdf(nama_file_saja) == stempel:
                    return True
            if not self.is_running or time.time() >= batas:
                return False
            time.sleep(0.25)

    def bersihkan_dialog(self):
        """Menutup dialog sisa agar percobaan ulang mulai dari kondisi bersih.

        Escape hanya dikirim bila fokus sedang berada di dialog/preview, supaya
        tabel aplikasi Java tidak ikut tertutup atau kehilangan pilihan baris.
        """
        mult = self.get_delay_multiplier()
        if not self.cek_jendela_aktif():
            pyautogui.press('escape')
            time.sleep(0.2 * mult)
            return

        judul = judul_jendela_aktif()
        if judul and judul != self._judul_aplikasi:
            for _ in range(2):
                pyautogui.press('escape')
                time.sleep(0.2 * mult)
                judul = judul_jendela_aktif()
                if not judul or judul in (
                    self._judul_aplikasi, self._judul_preview
                ):
                    break

        # Tutup preview yang masih terbuka. alt+f4 hanya dikirim saat fokus
        # bukan di aplikasi utama, agar aplikasi Java tidak ikut tertutup.
        for _ in range(3):
            if (
                not self._judul_preview
                or self._judul_preview == self._judul_aplikasi
                or self._judul_preview not in (daftar_judul_jendela() or [])
            ):
                break
            judul = judul_jendela_aktif()
            if not judul or judul == self._judul_aplikasi:
                self.log(
                    "[INFO] Jendela preview masih terbuka; tutup manual bila perlu."
                )
                break
            self.log("[INFO] Menutup jendela preview yang masih terbuka.")
            pyautogui.hotkey('alt', 'f4')
            time.sleep(0.4 * mult)

    def tunggu_pemulihan(self):
        """Jeda sebelum percobaan ulang, memberi waktu aplikasi Java pulih."""
        jeda = max(0.0, ambil_angka(self.pengaturan, "jeda_pemulihan", 30))
        if jeda <= 0:
            return self.is_running
        self.log(
            f"[JEDA] Menunggu {jeda:.0f} detik agar aplikasi Java pulih "
            "sebelum mencoba lagi..."
        )
        batas = time.time() + jeda
        while self.is_running and time.time() < batas:
            time.sleep(0.5)
        return self.is_running

    def klik_tombol_preview(self):
        """Mencari dan mengeklik tombol PRINT PREVIEW via 'tombol_preview.png'"""
        gambar = jalur_berkas('tombol_preview.png')
        if not os.path.exists(gambar):
            self.log("[ERROR] File 'tombol_preview.png' belum ada di folder aplikasi!")
            return False

        lokasi = self.tunggu_gambar(gambar, "Tombol PRINT PREVIEW")
        if lokasi:
            pyautogui.click(pyautogui.center(lokasi))
            return True

        self.log("[ERROR] Tombol PRINT PREVIEW tidak terlihat di layar!")
        self.simpan_screenshot_debug("preview")
        return False

    def baca_baris_tabel(self):
        """Membaca baris tabel aplikasi Java yang sedang fokus.

        Mengembalikan dict dari pembaca_layar (tanggal, no_transaksi, mentah,
        valid, kosong), atau None bila pembaca tidak tersedia / gagal.
        """
        if self._pembaca_layar is None:
            return None
        try:
            return self._pembaca_layar.baca_baris_sekarang()
        except Exception as e:
            self.log(f"[PERINGATAN] Gagal membaca baris tabel: {e}")
            return None

    def fokus_awal_halaman_baru(self, mult):
        """Pindahkan selektor ke transaksi pertama halaman baru (TAB 3x)."""
        for _ in range(3):
            pyautogui.press('tab')
            time.sleep(0.1 * mult)
        time.sleep(0.25 * mult)

    def klik_next_pagination(self, mult, sidik_sebelum=""):
        """Klik tombol NEXT lalu tunggu halaman baru benar-benar termuat.

        Setelah klik, TAB 3x untuk menempatkan selektor di transaksi pertama
        halaman baru. Halaman dianggap berganti bila nomor/isi baris berubah
        dibanding `sidik_sebelum`. Bila setelah batas waktu baris tetap sama
        (atau kosong), berarti tidak ada halaman baru -> False.
        """
        gambar = jalur_berkas('tombol_next.png')
        if not os.path.exists(gambar):
            self.log("[INFO] File 'tombol_next.png' tidak ada. Lewati pagination.")
            return False

        lokasi_next = self.cari_gambar(gambar)
        if not lokasi_next:
            self.log("[INFO] Tombol NEXT PAGINATION tidak ditemukan / Halaman Habis.")
            return False

        pyautogui.click(pyautogui.center(lokasi_next))
        self.log("[INFO] Klik NEXT PAGINATION... Menunggu halaman baru.")
        time.sleep(
            ambil_angka(self.pengaturan, "jeda_setelah_next", 2.5) * mult
        )
        self.fokus_awal_halaman_baru(mult)

        if self._pembaca_layar is None:
            # Tidak bisa memeriksa isi halaman: percayai jeda sebelumnya.
            return True

        # Koneksi bisa lambat: tunggu sampai batas waktu sebelum menyerah.
        timeout = max(3.0, ambil_angka(self.pengaturan, "timeout_jendela", 20))
        batas = time.time() + timeout
        while self.is_running and time.time() < batas:
            data = self.baca_baris_tabel()
            if data and data.get("valid"):
                sidik_baru = data.get("mentah", "")
                if not sidik_sebelum or sidik_baru != sidik_sebelum:
                    self.log("[INFO] Halaman baru termuat.")
                    return True
            time.sleep(0.5)

        if self.is_running:
            self.log(
                f"[INFO] Halaman baru tidak muncul setelah {timeout:.0f} detik. "
                "Transaksi pada tanggal ini sudah selesai."
            )
        return False

    def pindah_ke_baris_berikutnya(self, mult):
        """Mengembalikan fokus ke tabel dengan tekan TAB 8x lalu PANAH BAWAH 1x"""
        for _ in range(8):
            pyautogui.press('tab')
            time.sleep(0.02 * mult)
        
        time.sleep(0.1 * mult)
        pyautogui.press('down')
        time.sleep(0.3 * mult)

    def proses_cetak_pdf(self, nama_file_saja, mult):
        """Proses pengerjaan PDF (Poin 2 - 8).

        Jeda tetap diganti penantian sampai kondisi terpenuhi, dan setiap
        langkah penting diverifikasi. Bila aplikasi Java lambat/macet, fungsi
        ini mengembalikan False (bukan mengetik buta ke jendela lain) supaya
        transaksi bisa diulang.
        """
        pyautogui.PAUSE = 0.2 * mult  # Jeda aksi internal pyautogui
        cek = self.cek_jendela_aktif()
        # FORCE OVERWRITE: file lama dihapus dulu agar hasil proses ini
        # menjadi file yang tersimpan (file lama hilang). Setelah itu catat
        # stempel berkas sisa (bila hapus gagal) untuk deteksi PDF basi.
        self.hapus_pdf_lama(nama_file_saja)
        stempel_awal = self.stempel_pdf(nama_file_saja)
        # Judul preview selalu direset, supaya judul transaksi sebelumnya tidak
        # dipakai untuk memverifikasi penutupan jendela.
        self._judul_preview = ""
        judul_awal = judul_jendela_aktif() if cek else ""
        if judul_awal and judul_awal != self._judul_gui:
            self._judul_aplikasi = judul_awal
        # Daftar jendela sebelum preview dibuka: jendela lama tidak boleh
        # dianggap sebagai preview baru.
        judul_sebelum_preview = set(
            daftar_judul_jendela() or []
        ) if cek else set()

        # 1. Klik Print Preview (Poin 2)
        if not self.klik_tombol_preview():
            return False

        # 2. Tunggu JasperViewer benar-benar terbuka
        if cek:
            judul_preview = self.tunggu_jendela_baru(
                judul_sebelum_preview, "Jendela preview Jasper"
            )
            if judul_preview:
                self._judul_preview = judul_preview
                self.log(f"[INFO] Jendela preview terdeteksi: '{judul_preview}'")
            else:
                time.sleep(1.2 * mult)  # deteksi gagal -> pakai jeda lama
        else:
            time.sleep(1.2 * mult)

        # 3. TAB -> SPASI untuk pemicu Print (Poin 3)
        judul_sebelum = judul_jendela_aktif() if cek else ""
        pyautogui.press('tab')
        time.sleep(0.1 * mult)
        pyautogui.press('space')

        # 4. Tunggu dialog Print muncul sebelum memilih printer
        if cek:
            judul_print = self.tunggu_jendela_berubah(
                judul_sebelum, "Dialog Print", pola=("print", "cetak")
            )
            if not judul_print:
                self.log(
                    "[GAGAL] Dialog Print tidak muncul. Aplikasi Java "
                    "kemungkinan lambat atau koneksinya terputus."
                )
                self.simpan_screenshot_debug("dialog_print")
                return False
            if not self.tunggu_fokus(judul_print, "dialog Print"):
                return False
        else:
            time.sleep(1.1 * mult)

        # 5. Pilih Printer Microsoft Print to PDF & Enter (Poin 4)
        pyautogui.write("Microsoft Print to PDF", interval=0.02 * mult)
        judul_sebelum_save = judul_jendela_aktif() if cek else ""
        pyautogui.press('enter')

        # 6. Tunggu dialog 'Save Print Output As' muncul (Poin 5)
        judul_save = ""
        if cek:
            judul_save = (
                self.tunggu_jendela_berubah(
                    judul_sebelum_save,
                    "Dialog Save Print Output As",
                    pola=("save print output as", "simpan cetak", "save as", "simpan sebagai"),
                )
                or ""
            )
            if not judul_save:
                self.log(
                    "[GAGAL] Dialog penyimpanan tidak muncul. Nama file "
                    "tidak diketik agar tidak masuk ke jendela yang salah."
                )
                self.simpan_screenshot_debug("dialog_save")
                return False
            if not self.tunggu_fokus(judul_save, "dialog penyimpanan"):
                return False
        else:
            time.sleep(1.6 * mult)

        # 7. Ketik Nama File Saja & Enter (Poin 6 - 7)
        # Alt+N memastikan kursor ada di kolom 'File name', Ctrl+A menghapus
        # isi lama, sehingga nama file selalu tertulis utuh.
        # Path lengkap diketik bila folder tujuan sudah dipilih, supaya PDF
        # masuk ke folder itu dan tidak bergantung pada folder terakhir Java.
        folder_pdf = str(self.pengaturan.get("folder_pdf", "") or "").strip()
        if folder_pdf:
            nama_ketik = os.path.join(os.path.expanduser(folder_pdf), nama_file_saja)
        else:
            nama_ketik = nama_file_saja

        pyautogui.hotkey('alt', 'n')
        time.sleep(0.2 * mult)
        pyautogui.hotkey('ctrl', 'a')
        time.sleep(0.1 * mult)
        pyautogui.write(nama_ketik, interval=0.02 * mult)
        time.sleep(0.3 * mult)
        pyautogui.press('enter')
        time.sleep(0.4 * mult)

        # Dialog 'file sudah ada' bisa muncul saat percobaan ulang
        self.konfirmasi_timpa_file(judul_save)

        # 8. Pastikan dialog simpan benar-benar tertutup
        if cek and judul_save:
            if not self.tunggu_jendela_tertutup(judul_save, "Dialog simpan"):
                self.log(
                    "[GAGAL] Dialog simpan masih terbuka. Proses "
                    "penyimpanan tidak selesai."
                )
                self.simpan_screenshot_debug("dialog_macet")
                return False
        else:
            time.sleep(1.0 * mult)  # Tunggu proses render PDF selesai

        # 9. Menutup JasperViewer (Poin 8)
        pyautogui.hotkey('alt', 'f4')
        time.sleep(0.5 * mult)  # Kembali ke jendela aplikasi Java

        # 10. Pastikan jendela preview benar-benar tertutup
        if cek and self._judul_preview:
            tertutup = self.tunggu_jendela_tertutup(
                self._judul_preview, "Jendela preview Jasper"
            )
            if not tertutup and self._judul_preview in (
                daftar_judul_jendela() or []
            ):
                # alt+f4 sebelumnya bisa jatuh ke jendela lain; fokuskan
                # preview dengan judul yang pasti, lalu tutup sekali lagi.
                self.log(
                    "[INFO] Fokuskan dan tutup lagi jendela preview Jasper..."
                )
                if fokuskan_jendela(self._judul_preview):
                    time.sleep(0.3 * mult)
                    pyautogui.hotkey('alt', 'f4')
                    tertutup = self.tunggu_jendela_tertutup(
                        self._judul_preview, "Jendela preview Jasper"
                    )
            if not tertutup:
                self.log(
                    "[GAGAL] Jendela preview masih terbuka. Transaksi "
                    "dianggap belum selesai."
                )
                self.simpan_screenshot_debug("preview_macet")
                return False

        # 11. Verifikasi berkas benar-benar tersimpan (bukan berkas lama)
        if not self.verifikasi_pdf(nama_file_saja, stempel_awal):
            self.log(
                f"[GAGAL] File '{nama_file_saja}.pdf' tidak muncul atau "
                "tidak diperbarui di folder tujuan meski sudah ditunggu "
                "(kemungkinan penyimpanan gagal atau masih file lama)."
            )
            self.simpan_screenshot_debug("file_hilang")
            return False

        self.log(f"[BERHASIL] Tersimpan: {nama_file_saja}.pdf")
        return True

    def jalankan_otomatisasi(self, tanggal, no_awal, no_akhir, tanggal_target=None):
        """Fungsi Utama Pengendali Alur (dijalankan di thread pekerja)."""
        jumlah_transaksi = no_akhir - no_awal + 1

        if tanggal_target is None and pembaca_layar is not None:
            try:
                tanggal_target = datetime.strptime(tanggal, "%d-%m-%y").date()
            except ValueError:
                tanggal_target = None

        mult = self.get_delay_multiplier()

        self.log("=" * 45)
        self.log(f"Rentang transaksi: {no_awal} sampai {no_akhir} ({jumlah_transaksi} transaksi)")
        self.log(f"{self.transaksi_per_halaman} transaksi per halaman (pengaturan.json)")
        folder_pdf = str(self.pengaturan.get("folder_pdf", "") or "").strip()
        if folder_pdf:
            self.log(f"PDF disimpan ke folder: {folder_pdf}")
        else:
            self.log(
                "[PERINGATAN] Folder tujuan belum dipilih; PDF mengikuti "
                "folder terakhir aplikasi Java."
            )
        self.log("SEGERA BUKA & KLIK TABEL PADA APLIKASI JAVA!")
        if not self.cek_jendela_aktif():
            self.log(
                "[INFO] Pengecekan judul jendela nonaktif (cek_jendela=false "
                "atau bukan Windows)."
            )
        folder_pdf = str(self.pengaturan.get("folder_pdf", "") or "").strip()
        if self.pengaturan.get("verifikasi_file", True) and folder_pdf:
            self.log(f"[INFO] Verifikasi PDF di folder: {folder_pdf}")
        else:
            self.log(
                "[INFO] Verifikasi berkas nonaktif karena folder tujuan belum "
                "dipilih."
            )
        if self._pembaca_layar is None:
            self.log(
                "[PERINGATAN] Pembaca layar tidak tersedia. Tanggal transaksi "
                "tidak bisa diperiksa; alur memakai jumlah baris per halaman."
            )
        else:
            target_teks = (
                tanggal_target.strftime("%d-%m-%Y") if tanggal_target else "-"
            )
            self.log(
                "[INFO] Tanggal transaksi diperiksa dari kolom ke-2 "
                f"(target: {target_teks})."
            )
        self.log("=" * 45)

        hitung_mundur = max(
            0, ambil_angka(self.pengaturan, "hitung_mundur", 5, int)
        )
        for i in range(hitung_mundur, 0, -1):
            if not self.is_running:
                return
            self.log(f"Memulai otomatisasi dalam {i} detik...")
            time.sleep(1)
        self.log("[INFO] Otomatisasi berjalan...\n")

        counter_transaksi = no_awal
        jumlah_diproses = 0
        halaman = 1
        # Baris yang sudah dilewati pada halaman aktif. Saat resume di tengah
        # halaman, posisi awal dihitung sekali dari nomor transaksi; setelah
        # itu baris dihitung dari transaksi yang benar-benar diproses, bukan
        # ditebak dari nomor transaksi.
        baris_di_halaman = (counter_transaksi - 1) % self.transaksi_per_halaman
        sidik_baris_terakhir = ""

        while self.is_running and jumlah_diproses < jumlah_transaksi:
            self.log(f"=== Memproses Halaman {halaman} ===")
            tanggal_selesai = False

            # Proses baris sampai halaman penuh atau rentang transaksi habis.
            while (
                self.is_running
                and jumlah_diproses < jumlah_transaksi
                and baris_di_halaman < self.transaksi_per_halaman
            ):

                # Ambil nilai terbaru slider kecepatan jika pengguna mengubahnya di tengah jalan
                mult = self.get_delay_multiplier()

                # Periksa tanggal transaksi pada baris yang sedang fokus
                # (kolom ke-2, format dd-mm-yyyy).
                if self._pembaca_layar is not None:
                    data_baris = self.baca_baris_tabel()
                    if not data_baris or not data_baris.get("valid"):
                        self.log(
                            "[INFO] Baris aktif kosong / tanggal tidak terbaca. "
                            "Transaksi pada tanggal ini sudah selesai."
                        )
                        tanggal_selesai = True
                        break
                    tgl_baris = data_baris.get("tanggal")
                    if tanggal_target is not None and tgl_baris != tanggal_target:
                        tgl_teks = (
                            tgl_baris.strftime("%d-%m-%Y") if tgl_baris else "-"
                        )
                        self.log(
                            f"[INFO] Tanggal di baris aktif ({tgl_teks}) bukan "
                            f"tanggal target "
                            f"({tanggal_target.strftime('%d-%m-%Y')}). "
                            "Transaksi tanggal target sudah selesai."
                        )
                        tanggal_selesai = True
                        break
                    sidik_baris_terakhir = (
                        data_baris.get("mentah", "") or sidik_baris_terakhir
                    )

                digit_3 = f"{counter_transaksi:03d}"
                nama_file_saja = f"{tanggal}-{digit_3}"

                self.log(
                    f"-> Transaksi [{counter_transaksi}] "
                    f"({jumlah_diproses + 1}/{jumlah_transaksi})..."
                )

                # Coba ulang transaksi yang sama bila aplikasi Java lambat/macet,
                # supaya satu kendala sementara tidak membatalkan seluruh proses.
                maks_percobaan = 1 + max(
                    0, ambil_angka(self.pengaturan, "retry_transaksi", 2, int)
                )
                sukses = False
                for percobaan in range(1, maks_percobaan + 1):
                    if not self.is_running:
                        break
                    sukses = self.proses_cetak_pdf(nama_file_saja, mult)
                    if sukses:
                        break
                    if percobaan < maks_percobaan:
                        self.log(
                            f"[ULANG] Percobaan {percobaan}/{maks_percobaan} "
                            f"gagal. Mencoba lagi transaksi "
                            f"[{counter_transaksi}]..."
                        )
                        self.bersihkan_dialog()
                        if not self.tunggu_pemulihan():
                            break

                if not self.is_running:
                    break

                if not sukses:
                    self.log("[STOP] Proses terhenti karena kendala pada alur.")
                    self.catat_progres(counter_transaksi - 1, selesai=False)
                    self.hentikan_proses()
                    return

                counter_transaksi += 1
                jumlah_diproses += 1
                baris_di_halaman += 1
                self.catat_progres(counter_transaksi - 1)

                # Halaman penuh (20 baris): jangan turun baris, langsung
                # pindah halaman di luar loop ini.
                if baris_di_halaman >= self.transaksi_per_halaman:
                    break

                # Navigasi TAB 8x + DOWN 1x untuk pindah baris
                self.pindah_ke_baris_berikutnya(mult)

            if tanggal_selesai or not self.is_running:
                break
            if jumlah_diproses >= jumlah_transaksi:
                break
            if baris_di_halaman >= self.transaksi_per_halaman:
                berhasil_next = self.klik_next_pagination(
                    mult, sidik_baris_terakhir
                )
                if not berhasil_next:
                    self.log("[STOP] Data pada tanggal terpilih sudah habis.")
                    break
                baris_di_halaman = 0  # halaman baru dimulai dari baris pertama
                halaman += 1
            else:
                # Baris habis sebelum halaman penuh: data tanggal selesai.
                break

        selesai = jumlah_diproses >= jumlah_transaksi
        self.catat_progres(counter_transaksi - 1, selesai=selesai)

        if selesai:
            self.log("\n[SELESAI] Seluruh proses telah berakhir.")
        else:
            self.log(
                "\n[BERHENTI] Proses belum selesai. "
                "Gunakan tombol LANJUTKAN PROSES untuk melanjutkan."
            )
        self.hentikan_proses()


def ambil_kunci_instance(nama="AutomasiNota_InstanceLock"):
    """Ambil kunci single-instance.

    Windows: pakai named mutex. Jangan pakai bind port TCP karena Windows bisa
    mereservasi rentang port (Hyper-V/WinNAT), sehingga bind gagal dengan akses
    ditolak dan aplikasi salah mengira ada instance lain yang berjalan.

    Return handle kunci, atau None bila instance lain sudah memegang kunci.
    """
    if os.name == "nt":
        ERROR_ALREADY_EXISTS = 183
        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
        buat_mutex = kernel32.CreateMutexW
        buat_mutex.argtypes = [ctypes.c_void_p, ctypes.c_bool, ctypes.c_wchar_p]
        buat_mutex.restype = ctypes.c_void_p
        kernel32.CloseHandle.argtypes = [ctypes.c_void_p]
        kernel32.CloseHandle.restype = ctypes.c_bool

        handle = buat_mutex(None, False, nama)
        if not handle:
            # Tidak bisa membuat mutex: jangan blokir aplikasi.
            return object()
        if ctypes.get_last_error() == ERROR_ALREADY_EXISTS:
            kernel32.CloseHandle(handle)
            return None
        return handle

    kunci = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    try:
        kunci.bind(("127.0.0.1", 47653))
    except OSError:
        kunci.close()
        return None
    return kunci


if __name__ == "__main__":
    # Cegah dua instance berjalan bersamaan (bisa saling menimpa ketikan/klik).
    kunci_instance = ambil_kunci_instance()
    if kunci_instance is None:
        root = tk.Tk()
        root.withdraw()
        messagebox.showwarning(
            "Aplikasi Sudah Berjalan",
            "Aplikasi automasi ini sudah terbuka.\n"
            "Tutup instance sebelumnya terlebih dahulu.",
        )
        root.destroy()
        sys.exit(0)

    root = tk.Tk()
    app = AutoJasperApp(root)
    root.mainloop()
