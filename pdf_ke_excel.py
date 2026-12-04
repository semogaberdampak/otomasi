#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Mengubah tabel di dalam berkas PDF menjadi Excel (.xlsx) yang rapi.

Dipakai oleh bagian "Konversi PDF ke Excel" pada tab Pengaturan.

Isi berkas hasil (mengikuti berkas "FORMAT otomasi.xlsx"):
- Satu sheet per berkas PDF (nama sheet = nama berkas PDF).
- Baris 1 setiap sheet selalu judul kolom tetap:
  NO | PRODUK ID | NAMA PROD | HARGA | FISIK | TOTAL  (dibekukan/di-freeze).
- Semua tabel dari semua halaman ditulis berurutan di bawah judul itu; tidak
  ada baris judul "Halaman N - Tabel K" dan judul kolom tidak diulang.
- Kolom PDF dipetakan ke 6 kolom tetap lewat nama judul kolomnya ("PRODUK ID",
  "Nama Produk", "Total", ...). Bila judul kolom tidak terbaca, urutan kolom
  PDF dipakai apa adanya. Kolom lain di luar 6 kolom itu dibuang.
- Isi angka diberi format ribuan/desimal; tulisan hitung seperti "12+3" pada
  kolom Fisik dibiarkan sebagai teks agar bisa dihitung saat diinput.

Pembacaan PDF memakai PyMuPDF (`page.find_tables()`); halaman hasil scan
(gambar tanpa teks) dibaca dengan OCR lewat `rapidocr_onnxruntime` bila
terpasang, dan kemiringan halaman scan diukur lalu dikoreksi sebelum baris
dan kolom disusun. Penulisan memakai openpyxl.

Cara pakai dari cmd:
    python pdf_ke_excel.py "D:\\\\folder\\\\laporan.pdf"
    python pdf_ke_excel.py a.pdf b.pdf -o "D:\\\\folder\\\\gabungan.xlsx"
    python pdf_ke_excel.py laporan.pdf --halaman 3-7
"""
import argparse
import math
import os
import re

import pymupdf
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Kolom hasil Excel: sama dengan berkas "FORMAT otomasi.xlsx".
KOLOM_FINAL = ("NO", "PRODUK ID", "NAMA PROD", "HARGA", "FISIK", "TOTAL")
LEBAR_FINAL = (6, 14, 42, 12, 10, 12)
WARNA_GARIS = "BFBFBF"

# Nama kolom di PDF -> kolom tetap di atas. Dicocokkan tanpa spasi/tanda baca,
# jadi "PRODUK ID", "Produk_Id" dan "PRODUKID" sama-sama dikenali.
ALIAS_KOLOM = {
    0: ("no", "nomor", "nomor urut", "no urut", "urut"),
    1: (
        "produk id",
        "product id",
        "kode produk",
        "kode barang",
        "kode",
        "barcode",
        "id",
    ),
    2: (
        "nama prod",
        "nama produk",
        "nama barang",
        "nama",
        "produk",
        "barang",
        "deskripsi",
        "item",
    ),
    3: ("harga", "harga jual", "harga satuan", "harga rp", "hj"),
    4: (
        "fisik",
        "stock fisik",
        "stok fisik",
        "jumlah fisik",
        "qty fisik",
        "qty",
        "fisik stok",
    ),
    5: ("total", "jumlah", "total harga", "total stok", "subtotal"),
}

# Angka biasa ("12000") atau berpenanda ribuan ("1.200"), boleh berdesimal
# ("12,5"). Tulisan hitung seperti "12+3" bukan angka dan dibiarkan teks.
RE_ANGKA = re.compile(r"^-?(?:\d{1,3}(?:\.\d{3})+|\d+)(?:,\d+)?$")

# Urutan cara mendeteksi tabel pada satu halaman. Sebagian PDF (mis. cetakan
# Jasper/sistem gudang) menggambar tabel tanpa garis, atau garisnya berupa
# kotak isian, sehingga cara pertama tidak menemukan apa pun.
STRATEGI_TABEL = ("lines_strict", "lines", "text")
KOLOM_MIN = 2
BARIS_MIN = 2

# Pembacaan PDF hasil scan (halaman berisi gambar, tanpa teks).
OCR_DPI = 300
OCR_TOLERANSI_BARIS = 0.5  # fraksi tinggi huruf untuk menganggap satu baris
OCR_JARAK_KOLOM = 8.0  # titik PDF: jarak pemisah antarkolom
OCR_JARAK_AWAL = 6.0  # titik PDF: beda tepi kiri yang masih dianggap satu kolom
OCR_MAKS_MIRING = 5.0  # derajat kemiringan halaman scan yang dikoreksi
OCR_LANGKAH_MIRING = 0.2  # ketelitian pencarian sudut kemiringan
# Batas keyakinan OCR. Bawaan RapidOCR (0,5) membuang sel yang isinya satu
# digit ("5", "8") karena skornya rendah, padahal di form stok opname sel
# seperti itu justru yang penting.
OCR_SKOR_MIN = 0.3
OCR_BOX_MIN = 0.35
OCR_MIRING_MIN = 0.1  # derajat: di bawah ini dianggap lurus
_ocr = None  # None = belum dicoba, False = tidak tersedia

_GARIS = Side(style="thin", color=WARNA_GARIS)
KOTAK = Border(left=_GARIS, right=_GARIS, top=_GARIS, bottom=_GARIS)


def _rapikan_sel(nilai):
    """Mengubah isi sel apa adanya menjadi satu baris teks yang rapi."""
    if nilai is None:
        return ""
    teks = str(nilai).replace("\r", " ").replace("\n", " ")
    return re.sub(r"\s{2,}", " ", teks).strip()


def _buang_kolom_kosong(baris):
    """Membuang kolom kosong di tepi kiri/kanan saja.

    Kolom kosong di tengah (mis. kolom Total yang belum diisi pada form stok
    opname) harus tetap ada supaya posisi kolom tidak bergeser dan kolom itu
    bisa diisi di Excel.
    """
    if not baris:
        return baris
    jumlah = max(len(r) for r in baris)
    terisi = [k for k in range(jumlah) if any(k < len(r) and r[k] for r in baris)]
    if not terisi:
        return [[] for _ in baris]
    kiri, kanan = terisi[0], terisi[-1]
    return [[r[k] if k < len(r) else "" for k in range(kiri, kanan + 1)] for r in baris]


def _teks_sel(halaman, kotak):
    """Teks satu sel tabel, diambil per kotak agar spasi tetap utuh.

    `table.extract()` bawaan PyMuPDF menyambung huruf tanpa spasi pada
    sebagian PDF (mis. hasil cetak browser), jadi tiap sel dibaca ulang
    memakai `get_textbox` yang menghormati jarak antarkata.
    """
    if not kotak:
        return ""
    try:
        return _rapikan_sel(halaman.get_textbox(pymupdf.Rect(kotak)))
    except Exception:
        return ""


def _baris_dari_tabel(tabel, halaman):
    """Mengambil baris tabel dari objek tabel PyMuPDF, sudah dirapikan."""
    baris = []
    for baris_pdf in tabel.rows:
        isi = [_teks_sel(halaman, sel) for sel in baris_pdf.cells]
        if any(isi):
            baris.append(isi)
    return _buang_kolom_kosong(baris)


def _angka(teks):
    """Mengubah teks angka (format Indonesia) menjadi int/float."""
    teks = teks.strip()
    if not teks or not RE_ANGKA.fullmatch(teks):
        return None
    nilai = teks.replace(".", "")
    try:
        return float(nilai.replace(",", ".")) if "," in teks else int(nilai)
    except ValueError:
        return None


def _kunci_nama(teks):
    """Kunci pencocokan nama kolom: hanya huruf/angka, huruf kecil semua."""
    return re.sub(r"[^0-9a-z]+", "", str(teks or "").lower())


def _peta_kolom(kepala):
    """Indeks kolom PDF -> indeks kolom tetap, dicocokkan dari judul kolom.

    Nama yang sama persis didahulukan, lalu nama yang termuat di dalamnya
    (mis. "Harga (Rp)" -> Harga). Tiap kolom tetap hanya diisi satu kali.
    """
    calon = []
    for nomor, teks in enumerate(kepala or []):
        kunci = _kunci_nama(teks)
        if not kunci:
            continue
        for target, daftar in ALIAS_KOLOM.items():
            for alias in daftar:
                nama = _kunci_nama(alias)
                if not nama:
                    continue
                if kunci == nama:
                    calon.append((100 + len(nama), nomor, target))
                elif len(nama) >= 3 and nama in kunci:
                    calon.append((len(nama), nomor, target))
    calon.sort(reverse=True)
    peta, dipakai = {}, set()
    for _, nomor, target in calon:
        if nomor in peta or target in dipakai:
            continue
        peta[nomor] = target
        dipakai.add(target)
    return peta


def _peta_urut(jumlah):
    """Peta cadangan: kolom PDF dipakai sesuai urutan (NO, PRODUK ID, ...)."""
    return {i: i for i in range(min(jumlah, len(KOLOM_FINAL)))}


def _isi_final(baris, peta):
    """Isi satu baris PDF yang sudah ditempatkan pada 6 kolom tetap."""
    isi = [""] * len(KOLOM_FINAL)
    for nomor, teks in enumerate(baris):
        target = peta.get(nomor)
        if target is None or not teks:
            continue
        isi[target] = (isi[target] + " " + teks).strip() if isi[target] else teks
    return isi


def _kepala_tabel(baris):
    """Menentukan apakah baris pertama wajar dijadikan judul kolom."""
    if len(baris) < 2:
        return False
    isi = [s for s in baris[0] if s]
    if len(isi) < 2:
        return False
    angka = sum(1 for s in isi if _angka(s) is not None)
    return angka * 2 < len(isi)


def _mesin_ocr():
    """Mesin OCR (RapidOCR) bila terpasang, selain itu None.

    RapidOCR dipakai karena hanya butuh pip (tanpa program tambahan) dan
    ikut membawa modelnya. Pustaka dimuat sekali saja per proses.
    """
    global _ocr
    if _ocr is None:
        try:
            from rapidocr_onnxruntime import RapidOCR

            _ocr = RapidOCR()
        except Exception:
            _ocr = False
    return _ocr or None


def _abu(gambar):
    """Satu saluran keabuan dari larik gambar RGB/RGBA."""
    if gambar.ndim == 2:
        return gambar
    return gambar[:, :, :3].mean(axis=2)


def _sudut_miring(gambar):
    """Perkiraan kemiringan halaman (derajat) dari larik keabuan.

    Hasil scan jarang lurus sempurna. Baris teks yang rata menghasilkan
    proyeksi mendatar paling tajam (paling sedikit baris kosong di antaranya),
    jadi sudut yang membuat baris paling rapat itulah kemiringannya.
    """
    try:
        import numpy as np

        langkah = max(1, gambar.shape[1] // 900)
        gelap = gambar[::langkah, ::langkah] < 160
        ys, xs = np.nonzero(gelap)
        if len(xs) < 500:
            return 0.0
        xs = xs.astype(np.float32)
        ys = ys.astype(np.float32)
        terbaik, sudut_terbaik = -1.0, 0.0
        for sudut in np.arange(
            -OCR_MAKS_MIRING, OCR_MAKS_MIRING + 1e-9, OCR_LANGKAH_MIRING
        ):
            baris = ys - xs * math.tan(math.radians(float(sudut)))
            rapat = np.bincount(
                (baris - baris.min()).astype(np.int32)
            ).astype(np.float64)
            skor = float((rapat ** 2).sum())
            if skor > terbaik:
                terbaik, sudut_terbaik = skor, float(sudut)
        return sudut_terbaik
    except Exception:
        return 0.0


def _luruskan_kotak(kotak, sudut, lebar, tinggi):
    """Menggeser kotak hasil OCR seolah gambar diputar tegak sebesar `sudut`."""
    if not sudut:
        return kotak
    x0, y0, x1, y1 = kotak
    tengah_x = (x0 + x1) / 2 - lebar / 2
    tengah_y = (y0 + y1) / 2 - tinggi / 2
    rad = math.radians(-sudut)
    cos, sin = math.cos(rad), math.sin(rad)
    baru_x = tengah_x * cos - tengah_y * sin + lebar / 2
    baru_y = tengah_x * sin + tengah_y * cos + tinggi / 2
    setengah_lebar = (x1 - x0) / 2
    setengah_tinggi = (y1 - y0) / 2
    return (
        baru_x - setengah_lebar,
        baru_y - setengah_tinggi,
        baru_x + setengah_lebar,
        baru_y + setengah_tinggi,
    )


def _potongan_ocr(halaman):
    """Teks hasil OCR satu halaman: (daftar (teks, x0, y0, x1, y1), sudut)."""
    mesin = _mesin_ocr()
    if mesin is None or halaman.rotation % 360:
        return [], 0.0
    try:
        import numpy as np

        pix = halaman.get_pixmap(dpi=OCR_DPI)
        gambar = np.frombuffer(pix.samples, dtype=np.uint8).reshape(
            pix.height, pix.width, pix.n
        )
        if pix.n == 4:
            gambar = gambar[:, :, :3]
        hasil, _ = mesin(gambar, text_score=OCR_SKOR_MIN, box_thresh=OCR_BOX_MIN)
    except Exception:
        return [], 0.0
    sudut = _sudut_miring(_abu(gambar))
    if abs(sudut) < OCR_MIRING_MIN:
        sudut = 0.0
    skala = 72.0 / OCR_DPI
    potongan = []
    for isi in hasil or []:
        titik, teks, _skor = isi
        teks = _rapikan_sel(teks)
        if not teks:
            continue
        xs = [p[0] for p in titik]
        ys = [p[1] for p in titik]
        kotak = (min(xs), min(ys), max(xs), max(ys))
        kotak = _luruskan_kotak(kotak, sudut, pix.width, pix.height)
        potongan.append(
            (
                teks,
                kotak[0] * skala,
                kotak[1] * skala,
                kotak[2] * skala,
                kotak[3] * skala,
            )
        )
    return potongan, sudut


def _kelompok_baris(potongan):
    """Mengelompokkan potongan teks OCR menjadi baris visual (atas ke bawah)."""
    baris = []
    for p in sorted(potongan, key=lambda p: (p[2] + p[4]) / 2):
        tengah = (p[2] + p[4]) / 2
        tinggi = max(p[4] - p[2], 1.0)
        if baris:
            atas = baris[-1]
            batas = max(tinggi, atas["tinggi"]) * OCR_TOLERANSI_BARIS
            if abs(tengah - atas["tengah"]) <= batas:
                atas["isi"].append(p)
                atas["tengah"] = sum(
                    (q[2] + q[4]) / 2 for q in atas["isi"]
                ) / len(atas["isi"])
                atas["tinggi"] = max(atas["tinggi"], tinggi)
                continue
        baris.append({"tengah": tengah, "tinggi": tinggi, "isi": [p]})
    for b in baris:
        b["isi"].sort(key=lambda p: p[1])
        b["atas"] = min(p[2] for p in b["isi"])
        b["bawah"] = max(p[4] for p in b["isi"])
    return baris


def _kolom_ocr(potongan):
    """Batas kolom dari posisi mendatar potongan teks OCR.

    Kolom dikenali dari titik mulai teks (tepi kiri) yang berulang di banyak
    baris. Tepi kanan sengaja tidak dipakai: nama barang yang panjang bisa
    menyeberang ke kolom sebelah dan dulu membuat dua kolom menyatu.
    """
    kiri = sorted(p[1] for p in potongan)
    kelompok = []
    for x in kiri:
        if kelompok and x - kelompok[-1][-1] <= OCR_JARAK_AWAL:
            kelompok[-1].append(x)
        else:
            kelompok.append([x])
    # Posisi yang muncul sekali saja (teks nyasar/judul) tidak dijadikan kolom.
    awal = sorted(min(g) for g in kelompok if len(g) >= 2)
    if len(awal) < KOLOM_MIN:
        return _kolom_tumpang(potongan)
    kanan = max(p[3] for p in potongan)
    batas = [(awal[i], awal[i + 1]) for i in range(len(awal) - 1)] + [(awal[-1], kanan)]
    return batas


def _kolom_tumpang(potongan):
    """Cara cadangan: kolom dari teks yang saling bertumpang-tindih."""
    kolom = []
    for p in sorted(potongan, key=lambda p: p[1]):
        for k in kolom:
            if p[1] <= k[1] + OCR_JARAK_KOLOM and p[3] >= k[0]:
                k[0] = min(k[0], p[1])
                k[1] = max(k[1], p[3])
                break
        else:
            kolom.append([p[1], p[3]])
    return sorted(kolom, key=lambda k: k[0])


def _kolom_potongan(p, kolom):
    """Nomor kolom dengan tumpang-tindih terbesar terhadap potongan teks."""
    terbaik, luas = 0, -1.0
    for nomor, (kiri, kanan) in enumerate(kolom):
        tumpang = min(p[3], kanan) - max(p[1], kiri)
        if tumpang > luas:
            terbaik, luas = nomor, tumpang
    return terbaik


def _baris_matriks(baris_ocr, kolom):
    """Mengubah baris OCR menjadi sel sesuai kolom, beserta posisi vertikalnya."""
    hasil = []
    for b in baris_ocr:
        sel = [""] * len(kolom)
        for p in b["isi"]:
            nomor = _kolom_potongan(p, kolom)
            sel[nomor] = (sel[nomor] + " " + p[0]).strip()
        hasil.append(
            {"sel": sel, "atas": b["atas"], "bawah": b["bawah"], "tinggi": b["tinggi"]}
        )
    return hasil


def _gabung_baris_terlipat(baris):
    """Menyambung baris lanjutan dari sel yang teksnya terlipat dua baris.

    OCR membaca tiap baris cetak sebagai baris tersendiri, sehingga sel yang
    terlipat (mis. nama barang dua baris) muncul sebagai baris tambahan yang
    hanya berisi satu sel. Baris seperti itu ditempelkan ke baris di atasnya
    bila letaknya rapat dan kolomnya sama.
    """
    hasil = []
    for b in baris:
        isi = [i for i, s in enumerate(b["sel"]) if s]
        if hasil and len(isi) == 1 and hasil[-1]["sel"][isi[0]]:
            atas = hasil[-1]
            if b["atas"] - atas["bawah"] < max(atas["tinggi"], b["tinggi"]):
                i = isi[0]
                atas["sel"][i] = (atas["sel"][i] + " " + b["sel"][i]).strip()
                atas["bawah"] = b["bawah"]
                continue
        hasil.append(b)
    return hasil


def _buang_baris_pinggiran(matriks):
    """Membuang baris judul/kaki halaman yang hanya punya satu isian."""
    while matriks and sum(1 for s in matriks[0] if s) < KOLOM_MIN:
        matriks.pop(0)
    while matriks and sum(1 for s in matriks[-1] if s) < KOLOM_MIN:
        matriks.pop()
    return matriks


def _tabel_ocr(halaman):
    """Membaca satu halaman gambar (hasil scan) lalu menyusunnya jadi tabel.

    Return (daftar tabel, sudut kemiringan yang dikoreksi).
    """
    potongan, sudut = _potongan_ocr(halaman)
    if not potongan:
        return [], sudut
    baris_ocr = _kelompok_baris(potongan)
    # Kolom dihitung dari baris berisi beberapa potongan saja; judul halaman
    # yang memanjang bisa menutupi beberapa kolom sekaligus.
    isi_baris = [p for b in baris_ocr if len(b["isi"]) >= KOLOM_MIN for p in b["isi"]]
    kolom = _kolom_ocr(isi_baris or potongan)
    if len(kolom) < KOLOM_MIN:
        return [], sudut
    matriks = [
        b["sel"] for b in _gabung_baris_terlipat(_baris_matriks(baris_ocr, kolom))
    ]
    matriks = _buang_kolom_kosong(matriks)
    matriks = _buang_baris_pinggiran(matriks)
    if len(matriks) < BARIS_MIN or max(len(r) for r in matriks) < KOLOM_MIN:
        return [], sudut
    return [matriks], sudut


def _tabel_halaman(halaman):
    """Semua tabel pada satu halaman PDF, berupa daftar baris.

    Dicoba berurutan: garis tegas -> semua garis -> susunan teks. Hasil cara
    pertama yang menemukan tabel yang wajar dipakai, supaya halaman berisi
    paragraf biasa tidak ikut dipecah menjadi tabel palsu.
    """
    for strategi in STRATEGI_TABEL:
        try:
            tabel_pdf = halaman.find_tables(strategy=strategi)
        except Exception:
            continue
        hasil = []
        for tabel in tabel_pdf.tables:
            baris = _baris_dari_tabel(tabel, halaman)
            if len(baris) < BARIS_MIN:
                continue
            if max(len(r) for r in baris) < KOLOM_MIN:
                continue
            hasil.append(baris)
        if hasil:
            return hasil
    return []


def _nama_sheet(nama_berkas, dipakai):
    """Nama sheet aman dan unik (maksimal 31 karakter)."""
    dasar = os.path.splitext(os.path.basename(nama_berkas))[0]
    dasar = re.sub(r"[\\/*?:\[\]]", "-", dasar).strip() or "Sheet"
    dasar = dasar[:31]
    nama, nomor = dasar, 2
    while nama in dipakai:
        akhiran = f" ({nomor})"
        nama = dasar[: 31 - len(akhiran)] + akhiran
        nomor += 1
    return nama


def _tulis_kepala(ws):
    """Baris judul kolom tetap di baris 1 (sama dengan FORMAT otomasi.xlsx)."""
    for kolom, nama in enumerate(KOLOM_FINAL, 1):
        sel = ws.cell(row=1, column=kolom, value=nama)
        sel.border = KOTAK
    ws.freeze_panes = "A2"


def _tulis_baris(ws, nomor, isi):
    """Menulis satu baris data: garis tipis, angka rata kanan & berformat."""
    for kolom, teks in enumerate(isi, 1):
        nilai = _angka(teks)
        sel = ws.cell(row=nomor, column=kolom, value=nilai if nilai is not None else (teks or None))
        sel.border = KOTAK
        if nilai is not None:
            sel.number_format = "#,##0" if isinstance(nilai, int) else "#,##0.00"
            sel.alignment = Alignment(horizontal="right")


def _atur_lebar_kolom(ws):
    """Lebar kolom tetap supaya tidak berubah-ubah antarberkas."""
    for kolom, lebar in enumerate(LEBAR_FINAL, 1):
        ws.column_dimensions[get_column_letter(kolom)].width = lebar


def rentang_halaman(halaman_awal, halaman_akhir, jumlah_halaman):
    """Rentang halaman yang dipakai (1..jumlah); None bila di luar jangkauan."""
    awal = max(1, int(halaman_awal or 1))
    akhir = min(int(jumlah_halaman), int(halaman_akhir or jumlah_halaman))
    if awal > jumlah_halaman or awal > akhir:
        return None
    return awal, akhir


def _susun_berkas(pdf_path, ws, log, halaman_awal=1, halaman_akhir=None):
    """Menulis isi satu PDF ke sheet; return (halaman, tabel, baris, berteks, ocr)."""
    jumlah_halaman = 0
    ada_teks = False
    ocr_dipakai = False
    jumlah_tabel = 0
    jumlah_baris = 0
    baris = 2  # baris 1 dipakai judul kolom tetap
    _tulis_kepala(ws)

    with pymupdf.open(pdf_path) as doc:
        rentang = rentang_halaman(halaman_awal, halaman_akhir, doc.page_count)
        if rentang is None:
            log(
                f"  Halaman {halaman_awal}-{halaman_akhir or halaman_awal} "
                f"di luar jangkauan: berkas ini {doc.page_count} halaman."
            )
            return 0, 0, 0, False, False
        awal, akhir = rentang
        if (awal, akhir) != (1, doc.page_count):
            log(f"  Halaman yang dibaca: {awal}-{akhir} dari {doc.page_count}.")
        for nomor_halaman in range(awal, akhir + 1):
            halaman = doc[nomor_halaman - 1]
            jumlah_halaman += 1
            berteks = bool(halaman.get_text().strip())
            ada_teks = ada_teks or berteks
            tabel = _tabel_halaman(halaman)
            if not tabel and not berteks:
                log(f"  Hal {nomor_halaman}: berupa gambar, dibaca dengan OCR...")
                tabel, sudut = _tabel_ocr(halaman)
                if sudut:
                    log(
                        f"  Hal {nomor_halaman}: halaman miring "
                        f"{sudut:+.1f} derajat, diluruskan dulu."
                    )
                if tabel:
                    ada_teks = True
                    ocr_dipakai = True
            if not tabel:
                log(f"  Hal {nomor_halaman}: tidak ada tabel, dilewati.")
                continue
            for nomor_tabel, isi_pdf in enumerate(tabel, 1):
                jumlah_kolom = max(len(r) for r in isi_pdf)
                kepala = isi_pdf[0] if _kepala_tabel(isi_pdf) else []
                peta = _peta_kolom(kepala)
                if len(peta) < KOLOM_MIN:
                    peta = _peta_urut(jumlah_kolom)
                    log(
                        f"  Hal {nomor_halaman} tabel {nomor_tabel}: judul "
                        "kolom tidak dikenali, kolom dipakai sesuai urutan."
                    )
                isi = isi_pdf[1:] if kepala else isi_pdf
                ditulis = 0
                for r in isi:
                    if kepala and [_rapikan_sel(s) for s in r] == [
                        _rapikan_sel(s) for s in kepala
                    ]:
                        continue  # judul kolom yang terulang
                    isi_baru = _isi_final(r, peta)
                    if sum(1 for s in isi_baru if s) < KOLOM_MIN:
                        continue  # baris judul/kaki halaman
                    _tulis_baris(ws, baris, isi_baru)
                    baris += 1
                    ditulis += 1
                log(
                    f"  Hal {nomor_halaman} tabel {nomor_tabel}: "
                    f"{len(isi_pdf)} baris x {jumlah_kolom} kolom "
                    f"-> {ditulis} baris."
                )
                jumlah_tabel += 1
                jumlah_baris += ditulis

    _atur_lebar_kolom(ws)
    return jumlah_halaman, jumlah_tabel, jumlah_baris, ada_teks, ocr_dipakai


def konversi_berkas(
    daftar_pdf, xlsx_path, log=print, halaman_awal=None, halaman_akhir=None
):
    """Mengubah satu/lebih PDF menjadi satu workbook Excel.

    `halaman_awal`/`halaman_akhir` membatasi halaman yang dibaca (None =
    semua). Return dict: {'berkas', 'halaman', 'tabel'}. Melempar ValueError
    bila tidak ada tabel sama sekali yang bisa diambil.
    """
    daftar = [p for p in daftar_pdf if p]
    if not daftar:
        raise ValueError("Belum ada berkas PDF yang dipilih.")

    # Periksa rentang halaman lebih dulu supaya pesannya jelas.
    if halaman_awal or halaman_akhir:
        for pdf_path in daftar:
            with pymupdf.open(pdf_path) as doc:
                jumlah = doc.page_count
            if rentang_halaman(halaman_awal, halaman_akhir, jumlah) is None:
                raise ValueError(
                    f"Halaman {halaman_awal or 1}-{halaman_akhir or jumlah} "
                    f"di luar jangkauan: {os.path.basename(pdf_path)} hanya "
                    f"{jumlah} halaman."
                )

    wb = Workbook()
    wb.remove(wb.active)
    total_halaman = total_tabel = total_baris = 0
    ada_teks = ocr_dipakai = False
    for pdf_path in daftar:
        nama = os.path.basename(pdf_path)
        log(f"[PDF] {nama}")
        ws = wb.create_sheet(_nama_sheet(nama, wb.sheetnames))
        halaman, tabel, jumlah_baris, berteks, berocr = _susun_berkas(
            pdf_path, ws, log, halaman_awal, halaman_akhir
        )
        total_halaman += halaman
        total_tabel += tabel
        total_baris += jumlah_baris
        ada_teks = ada_teks or berteks
        ocr_dipakai = ocr_dipakai or berocr
        if tabel == 0:
            wb.remove(ws)
            log(f"  Tidak ada tabel di {nama}.")
        else:
            log(f"  {halaman} halaman, {tabel} tabel, {jumlah_baris} baris data.")

    if total_tabel == 0:
        saran = ""
        if halaman_awal or halaman_akhir:
            saran = (
                f"\n\nHalaman yang dibaca: {halaman_awal or 1}-"
                f"{halaman_akhir or 'akhir'}. Bila tabel ada di halaman lain, "
                "ubah rentang halaman atau kosongkan isinya."
            )
        if ada_teks:
            raise ValueError(
                "Teks PDF terbaca, tetapi tabelnya tidak bisa dikenali "
                "(susunan kolomnya tidak teratur).\n\n"
                "Coba cetak/simpan PDF itu dari aplikasi asalnya dengan "
                "opsi \"Print to PDF\" biasa, atau kirim berkasnya ke "
                "pembuat aplikasi agar cara pembacaannya disesuaikan."
                + saran
            )
        if _mesin_ocr() is None:
            raise ValueError(
                "Isi PDF ini berupa gambar (hasil scan/foto), sehingga teksnya "
                "perlu dibaca dengan OCR.\n\n"
                "Pembaca OCR belum terpasang. Tutup aplikasi, klik "
                "launch.bat sekali agar pustaka OCR ikut terpasang, lalu "
                "coba lagi."
            )
        raise ValueError(
            "Isi PDF ini berupa gambar (hasil scan/foto). OCR sudah dicoba, "
            "tetapi tabelnya tidak berhasil dikenali.\n\n"
            "Pastikan hasil scan cukup tajam dan tidak miring, atau minta "
            "berkas PDF asli yang teksnya masih bisa dipilih."
            + saran
        )

    wb.save(xlsx_path)
    return {
        "berkas": len(daftar),
        "halaman": total_halaman,
        "tabel": total_tabel,
        "baris": total_baris,
        "xlsx": xlsx_path,
    }


def urai_rentang(teks):
    """Mengurai "3-7", "4" atau "3-" menjadi (awal, akhir).

    Mengembalikan (None, None) untuk teks kosong dan melempar ValueError bila
    bentuknya tidak dikenali.
    """
    teks = str(teks or "").strip()
    if not teks:
        return None, None
    cocok = re.fullmatch(r"(\d*)\s*-?\s*(\d*)", teks)
    if not cocok or not (cocok.group(1) or cocok.group(2)):
        raise ValueError(f"Rentang halaman tidak dikenali: {teks}")
    awal = int(cocok.group(1)) if cocok.group(1) else None
    akhir = int(cocok.group(2)) if cocok.group(2) else None
    if awal and akhir and akhir < awal:
        raise ValueError(f"Halaman akhir lebih kecil dari awal: {teks}")
    return awal, akhir


def main():
    parser = argparse.ArgumentParser(
        description="Konversi tabel PDF ke Excel yang rapi."
    )
    parser.add_argument("pdf", nargs="+", help="satu atau lebih berkas PDF")
    parser.add_argument(
        "-o", "--keluaran", help="berkas xlsx hasil (bawaan: <pdf pertama>-tabel.xlsx)"
    )
    parser.add_argument(
        "--halaman",
        help="rentang halaman yang dibaca, mis. 1-3 atau 4- (bawaan: semua)",
    )
    args = parser.parse_args()
    try:
        halaman_awal, halaman_akhir = urai_rentang(args.halaman)
    except ValueError as e:
        parser.error(str(e))
    keluaran = args.keluaran or (
        os.path.splitext(args.pdf[0])[0] + "-tabel.xlsx"
    )
    info = konversi_berkas(
        args.pdf,
        keluaran,
        log=print,
        halaman_awal=halaman_awal,
        halaman_akhir=halaman_akhir,
    )
    print(
        f"Selesai: {info['tabel']} tabel dari {info['berkas']} berkas "
        f"({info['halaman']} halaman) -> {keluaran}"
    )


if __name__ == "__main__":
    main()
