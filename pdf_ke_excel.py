#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Mengubah tabel di dalam berkas PDF menjadi Excel (.xlsx) yang rapi.

Dipakai oleh bagian "Konversi PDF ke Excel" pada tab Pengaturan.

Isi berkas hasil:
- Satu sheet per berkas PDF (nama sheet = nama berkas PDF).
- Setiap tabel di halaman ditulis berurutan, didahului judul
  "Halaman N - Tabel K", sehingga tabel tidak saling menempel.
- Baris pertama tabel dianggap judul kolom: ditebalkan, diberi latar, dan
  dibekukan (freeze pane).
- Tabel lanjutan (judul kolomnya sama persis dengan tabel sebelumnya pada
  berkas yang sama, mis. tabel yang terpotong ke halaman berikutnya)
  disambung tanpa mengulang judul kolom.
- Lebar kolom dihitung dari isi, angka dirapikan ke kanan dan diberi format
  ribuan/desimal, semua sel memakai garis tipis dan teks terlipat.

Pembacaan PDF memakai PyMuPDF (`page.find_tables()`); halaman hasil scan
(gambar tanpa teks) dibaca dengan OCR lewat `rapidocr_onnxruntime` bila
terpasang. Penulisan memakai openpyxl.

Cara pakai dari cmd:
    python pdf_ke_excel.py "D:\\\\folder\\\\laporan.pdf"
    python pdf_ke_excel.py a.pdf b.pdf -o "D:\\\\folder\\\\gabungan.xlsx"
    python pdf_ke_excel.py laporan.pdf --halaman 3-7
"""
import argparse
import os
import re

import pymupdf
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

LEBAR_MIN = 9
LEBAR_MAKS = 55
WARNA_JUDUL = "1F4E79"
WARNA_KEPALA = "DDEBF7"
WARNA_GARIS = "BFBFBF"

RE_ANGKA = re.compile(r"^-?\d{1,3}(?:\.\d{3})*(?:,\d+)?$")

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


def _potongan_ocr(halaman):
    """Teks hasil OCR satu halaman: daftar (teks, x0, y0, x1, y1) di titik PDF."""
    mesin = _mesin_ocr()
    if mesin is None or halaman.rotation % 360:
        return []
    try:
        import numpy as np

        pix = halaman.get_pixmap(dpi=OCR_DPI)
        gambar = np.frombuffer(pix.samples, dtype=np.uint8).reshape(
            pix.height, pix.width, pix.n
        )
        if pix.n == 4:
            gambar = gambar[:, :, :3]
        hasil, _ = mesin(gambar)
    except Exception:
        return []
    skala = 72.0 / OCR_DPI
    potongan = []
    for isi in hasil or []:
        titik, teks, _skor = isi
        teks = _rapikan_sel(teks)
        if not teks:
            continue
        xs = [p[0] for p in titik]
        ys = [p[1] for p in titik]
        potongan.append(
            (teks, min(xs) * skala, min(ys) * skala, max(xs) * skala, max(ys) * skala)
        )
    return potongan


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
    """Menentukan batas kolom dari posisi mendatar potongan teks OCR."""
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
    """Membaca satu halaman gambar (hasil scan) lalu menyusunnya jadi tabel."""
    potongan = _potongan_ocr(halaman)
    if not potongan:
        return []
    baris_ocr = _kelompok_baris(potongan)
    # Kolom dihitung dari baris berisi beberapa potongan saja; judul halaman
    # yang memanjang bisa menutupi beberapa kolom sekaligus.
    isi_baris = [p for b in baris_ocr if len(b["isi"]) >= KOLOM_MIN for p in b["isi"]]
    kolom = _kolom_ocr(isi_baris or potongan)
    if len(kolom) < KOLOM_MIN:
        return []
    matriks = [
        b["sel"] for b in _gabung_baris_terlipat(_baris_matriks(baris_ocr, kolom))
    ]
    matriks = _buang_kolom_kosong(matriks)
    matriks = _buang_baris_pinggiran(matriks)
    if len(matriks) < BARIS_MIN or max(len(r) for r in matriks) < KOLOM_MIN:
        return []
    return [matriks]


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


def _tulis_baris(ws, nomor, isi, tebal=False, latar=None):
    """Menulis satu baris sel lengkap dengan garis, lipatan, dan angka."""
    for kolom, teks in enumerate(isi, 1):
        nilai = _angka(teks)
        sel = ws.cell(row=nomor, column=kolom, value=nilai if nilai is not None else teks)
        sel.border = KOTAK
        sel.font = Font(bold=tebal, color=WARNA_JUDUL if tebal else None)
        if latar:
            sel.fill = PatternFill("solid", fgColor=latar)
        if nilai is not None:
            sel.number_format = "#,##0" if isinstance(nilai, int) else "#,##0.00"
            sel.alignment = Alignment(horizontal="right", vertical="top")
        else:
            sel.alignment = Alignment(vertical="top", wrap_text=True)


def _tulis_tabel(ws, baris, peta_lebar, mulai):
    """Menulis satu tabel mulai baris `mulai`; return baris berikutnya."""
    jumlah_kolom = max(len(r) for r in baris)
    for nomor_kolom in range(jumlah_kolom):
        for r in baris:
            isi = r[nomor_kolom] if nomor_kolom < len(r) else ""
            if len(isi) > peta_lebar.get(nomor_kolom, 0):
                peta_lebar[nomor_kolom] = len(isi)
    for r in baris:
        r += [""] * (jumlah_kolom - len(r))
    for i, r in enumerate(baris):
        _tulis_baris(
            ws,
            mulai + i,
            r,
            tebal=(i == 0),
            latar=WARNA_KEPALA if i == 0 else None,
        )
    return mulai + len(baris)


def _atur_lebar_kolom(ws, peta_lebar):
    """Mengatur lebar kolom berdasarkan isi (dibatasi agar tetap terbaca)."""
    for kolom in range(max(peta_lebar) + 1 if peta_lebar else 0):
        lebar = peta_lebar.get(kolom, LEBAR_MIN) + 2
        ws.column_dimensions[get_column_letter(kolom + 1)].width = max(
            LEBAR_MIN, min(LEBAR_MAKS, lebar)
        )


def rentang_halaman(halaman_awal, halaman_akhir, jumlah_halaman):
    """Rentang halaman yang dipakai (1..jumlah); None bila di luar jangkauan."""
    awal = max(1, int(halaman_awal or 1))
    akhir = min(int(jumlah_halaman), int(halaman_akhir or jumlah_halaman))
    if awal > jumlah_halaman or awal > akhir:
        return None
    return awal, akhir


def _susun_berkas(pdf_path, ws, log, halaman_awal=1, halaman_akhir=None):
    """Menulis tabel satu PDF ke sheet; return (halaman, tabel, berteks, ocr)."""
    jumlah_halaman = 0
    ada_teks = False
    ocr_dipakai = False
    jumlah_tabel = 0
    peta_lebar = {}
    kepala_sebelum = []
    baris_kepala_pertama = None
    baris = 1  # baris berikutnya yang boleh ditulis

    with pymupdf.open(pdf_path) as doc:
        rentang = rentang_halaman(halaman_awal, halaman_akhir, doc.page_count)
        if rentang is None:
            log(
                f"  Halaman {halaman_awal}-{halaman_akhir or halaman_awal} "
                f"di luar jangkauan: berkas ini {doc.page_count} halaman."
            )
            return 0, 0, False, False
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
                tabel = _tabel_ocr(halaman)
                if tabel:
                    ada_teks = True
                    ocr_dipakai = True
            if not tabel:
                log(f"  Hal {nomor_halaman}: tidak ada tabel, dilewati.")
                continue
            for nomor_tabel, isi_pdf in enumerate(tabel, 1):
                log(
                    f"  Hal {nomor_halaman} tabel {nomor_tabel}: "
                    f"{len(isi_pdf)} baris x "
                    f"{max(len(r) for r in isi_pdf)} kolom."
                )
                kepala = []
                if _kepala_tabel(isi_pdf):
                    kepala = isi_pdf[0]
                else:
                    log(
                        f"  Hal {nomor_halaman} tabel {nomor_tabel}: "
                        "tanpa judul kolom."
                    )
                lanjutan = bool(kepala) and kepala == kepala_sebelum
                kepala_sebelum = kepala or kepala_sebelum
                isi = isi_pdf[1:] if lanjutan and kepala else isi_pdf

                # Baris kosong pemisah antartabel (tidak sesudah tabel terakhir).
                if jumlah_tabel:
                    baris += 1
                judul = ws.cell(
                    row=baris,
                    column=1,
                    value=f"Halaman {nomor_halaman} - Tabel {nomor_tabel}",
                )
                judul.font = Font(bold=True, size=11, color=WARNA_JUDUL)
                if baris_kepala_pertama is None:
                    baris_kepala_pertama = baris + 1 if kepala else None
                baris = _tulis_tabel(ws, isi, peta_lebar, baris + 1)
                jumlah_tabel += 1

    if baris_kepala_pertama:
        ws.freeze_panes = f"A{baris_kepala_pertama + 1}"
    _atur_lebar_kolom(ws, peta_lebar)
    ws.sheet_view.showGridLines = False
    return jumlah_halaman, jumlah_tabel, ada_teks, ocr_dipakai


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
    total_halaman = total_tabel = 0
    ada_teks = ocr_dipakai = False
    for pdf_path in daftar:
        nama = os.path.basename(pdf_path)
        log(f"[PDF] {nama}")
        ws = wb.create_sheet(_nama_sheet(nama, wb.sheetnames))
        halaman, tabel, berteks, berocr = _susun_berkas(
            pdf_path, ws, log, halaman_awal, halaman_akhir
        )
        total_halaman += halaman
        total_tabel += tabel
        ada_teks = ada_teks or berteks
        ocr_dipakai = ocr_dipakai or berocr
        if tabel == 0:
            wb.remove(ws)
            log(f"  Tidak ada tabel di {nama}.")
        else:
            log(f"  {halaman} halaman, {tabel} tabel.")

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
