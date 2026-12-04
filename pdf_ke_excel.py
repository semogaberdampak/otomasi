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

Pembacaan PDF memakai PyMuPDF (`page.find_tables()`), penulisan memakai
openpyxl - keduanya sudah ada di requirements.txt.

Cara pakai dari cmd:
    python pdf_ke_excel.py "D:\\\\folder\\\\laporan.pdf"
    python pdf_ke_excel.py a.pdf b.pdf -o "D:\\\\folder\\\\gabungan.xlsx"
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

_GARIS = Side(style="thin", color=WARNA_GARIS)
KOTAK = Border(left=_GARIS, right=_GARIS, top=_GARIS, bottom=_GARIS)


def _rapikan_sel(nilai):
    """Mengubah isi sel apa adanya menjadi satu baris teks yang rapi."""
    if nilai is None:
        return ""
    teks = str(nilai).replace("\r", " ").replace("\n", " ")
    return re.sub(r"\s{2,}", " ", teks).strip()


def _buang_kolom_kosong(baris):
    """Membuang kolom yang kosong di semua baris."""
    if not baris:
        return baris
    jumlah = max(len(r) for r in baris)
    dipakai = [
        k for k in range(jumlah) if any(k < len(r) and r[k] for r in baris)
    ]
    return [[r[k] if k < len(r) else "" for k in dipakai] for r in baris]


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


def _susun_berkas(pdf_path, ws, log):
    """Menulis semua tabel satu PDF ke sheet; return (halaman, tabel, berteks)."""
    jumlah_halaman = 0
    ada_teks = False
    jumlah_tabel = 0
    peta_lebar = {}
    kepala_sebelum = []
    baris_kepala_pertama = None
    baris = 1  # baris berikutnya yang boleh ditulis

    with pymupdf.open(pdf_path) as doc:
        for nomor_halaman, halaman in enumerate(doc, 1):
            jumlah_halaman += 1
            if not ada_teks and halaman.get_text().strip():
                ada_teks = True
            tabel = _tabel_halaman(halaman)
            if not tabel:
                log(f"  Hal {nomor_halaman}: tidak ada tabel, dilewati.")
                continue
            for nomor_tabel, isi_pdf in enumerate(tabel, 1):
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
    return jumlah_halaman, jumlah_tabel, ada_teks


def konversi_berkas(daftar_pdf, xlsx_path, log=print):
    """Mengubah satu/lebih PDF menjadi satu workbook Excel.

    Return dict: {'berkas', 'halaman', 'tabel'}. Melempar ValueError bila
    tidak ada tabel sama sekali yang bisa diambil.
    """
    daftar = [p for p in daftar_pdf if p]
    if not daftar:
        raise ValueError("Belum ada berkas PDF yang dipilih.")

    wb = Workbook()
    wb.remove(wb.active)
    total_halaman = total_tabel = 0
    ada_teks = False
    for pdf_path in daftar:
        nama = os.path.basename(pdf_path)
        log(f"[PDF] {nama}")
        ws = wb.create_sheet(_nama_sheet(nama, wb.sheetnames))
        halaman, tabel, berteks = _susun_berkas(pdf_path, ws, log)
        total_halaman += halaman
        total_tabel += tabel
        ada_teks = ada_teks or berteks
        if tabel == 0:
            wb.remove(ws)
            log(f"  Tidak ada tabel di {nama}.")
        else:
            log(f"  {halaman} halaman, {tabel} tabel.")

    if total_tabel == 0:
        if ada_teks:
            raise ValueError(
                "Teks PDF terbaca, tetapi tabelnya tidak bisa dikenali "
                "(susunan kolomnya tidak teratur).\n\n"
                "Coba cetak/simpan PDF itu dari aplikasi asalnya dengan "
                "opsi \"Print to PDF\" biasa, atau kirim berkasnya ke "
                "pembuat aplikasi agar cara pembacaannya disesuaikan."
            )
        raise ValueError(
            "Isi PDF ini berupa gambar (hasil scan/foto), sehingga tidak ada "
            "teks dan tabel yang bisa diambil.\n\n"
            "Perlu dikenali dulu dengan OCR, atau minta berkas PDF asli yang "
            "teksnya masih bisa dipilih."
        )

    wb.save(xlsx_path)
    return {
        "berkas": len(daftar),
        "halaman": total_halaman,
        "tabel": total_tabel,
        "xlsx": xlsx_path,
    }


def main():
    parser = argparse.ArgumentParser(
        description="Konversi tabel PDF ke Excel yang rapi."
    )
    parser.add_argument("pdf", nargs="+", help="satu atau lebih berkas PDF")
    parser.add_argument(
        "-o", "--keluaran", help="berkas xlsx hasil (bawaan: <pdf pertama>-tabel.xlsx)"
    )
    args = parser.parse_args()
    keluaran = args.keluaran or (
        os.path.splitext(args.pdf[0])[0] + "-tabel.xlsx"
    )
    info = konversi_berkas(args.pdf, keluaran, log=print)
    print(
        f"Selesai: {info['tabel']} tabel dari {info['berkas']} berkas "
        f"({info['halaman']} halaman) -> {keluaran}"
    )


if __name__ == "__main__":
    main()
